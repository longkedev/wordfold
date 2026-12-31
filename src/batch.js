// Batch rendering: one complete .docx per record (certificates, award letters, mail merge).
//
// Unlike renderTemplate() — which repeats one table row per record inside a single document —
// renderEach() renders the whole template for every record and writes a separate file. The
// template is read and compiled once; every package part that contains no placeholder (styles,
// themes, images, headers without fields, settings, fonts …) is copied byte-for-byte into each
// output, and only `<w:t>` text nodes holding `${field}` / `{{ field }}` are touched. Memory is
// O(template size + one record), independent of the number of records.

import { existsSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve, sep } from 'node:path';
import { deflateRawSync } from 'node:zlib';
import { ZipWriter, crc32, scanZip } from './zip.js';
import { listRelatedParts, materialize, resolveMainEntry } from './reader.js';
import { compileRow, lookupField, lookupVar, slotXml, valueToString } from './template.js';
import { detectFormat, isSupportedFormat, unsupportedFormatMessage } from './sniff.js';

const LOOP_MARKER = '#rows';
const PLACEHOLDER = /\$\{\s*([^{}\s]+)\s*\}|\{\{\s*([^{}\s]+)\s*\}\}/g;
const MAX_BASENAME = 100;
const WINDOWS_RESERVED = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;
// Media that is already compressed: storing it beats deflating it again for every document.
const STORE_EXT = /\.(?:png|jpe?g|gif|webp|bmp|tiff?|zip|gz|mp3|mp4|m4a|m4v|mov|avi|woff2?|ogg|opus|webm)$/i;

/** Prepare one archive entry: raw deflate bytes + CRC, or stored bytes for media. */
function encodeEntry(entryName, data, { compress, level }) {
  const bytes = Buffer.isBuffer(data) ? data : Buffer.from(data);
  if (!compress || STORE_EXT.test(entryName)) {
    return { method: 0, data: bytes, crc: crc32(bytes), csize: bytes.length, usize: bytes.length };
  }
  const deflated = deflateRawSync(bytes, { level });
  return { method: 8, data: deflated, crc: crc32(bytes), csize: deflated.length, usize: bytes.length };
}

function batchError(code, message) {
  const err = new Error(message);
  err.code = code;
  return err;
}

function sanitizeFileName(input, ordinal) {
  let name = String(input ?? '');
  // replace path separators and characters Windows/macOS reject with an underscore
  name = name.replace(/[\\/:*?"<>|\u0000-\u001f\u007f]/g, '_');
  // dot segments and leading dots would create hidden files or break "no traversal" assumptions
  name = name.replace(/^\.+/, '').replace(/\s+/g, ' ').trim();
  name = name.replace(/\.{2,}/g, '.');
  name = name.replace(/[. ]+$/, '');
  if (!name) name = `document-${String(ordinal).padStart(4, '0')}`;
  const hasExt = /\.docx$/i.test(name);
  let base = hasExt ? name.slice(0, -5) : name;
  if (base.length > MAX_BASENAME) base = base.slice(0, MAX_BASENAME).replace(/[. ]+$/, '');
  if (!base) base = `document-${String(ordinal).padStart(4, '0')}`;
  if (WINDOWS_RESERVED.test(base)) base = `_${base}`;
  return `${base}.docx`;
}

/**
 * Resolve one placeholder value from the record, then from global `vars`. Blank strings count
 * as absent: an empty spreadsheet cell should fall back to `vars` and fail `strict`.
 */
function resolveValue(field, record, vars, columnIndex) {
  const fromRecord = lookupField(record, field, columnIndex);
  if (fromRecord !== undefined && fromRecord !== null) {
    const text = valueToString(fromRecord);
    if (text.trim() !== '') return { found: true, text };
  }
  const fromVars = lookupVar(vars, field);
  if (fromVars !== undefined && fromVars !== null) {
    const text = valueToString(fromVars);
    if (text.trim() !== '') return { found: true, text };
  }
  return { found: false, text: '' };
}

function renderCompiled(compiled, record, vars, columnIndex, strict, recordIndex, recordName) {
  let out = '';
  for (const chunk of compiled.chunks) {
    if (typeof chunk === 'string') {
      out += chunk;
      continue;
    }
    const field = chunk.field;
    if (field === LOOP_MARKER) continue; // row-loop marker has no meaning per document
    const resolved = resolveValue(field, record, vars, columnIndex);
    if (!resolved.found) {
      if (strict) {
        const err = batchError(
          'ERR_TEMPLATE_MISSING_FIELD',
          `wordfold: record ${recordIndex + 1}${recordName ? ` (${recordName})` : ''} has no value for field "${field}" (strict mode)`,
        );
        err.recordIndex = recordIndex;
        err.field = field;
        throw err;
      }
      continue; // blank: a printed certificate must not show `${field}`
    }
    out += slotXml(resolved.text);
  }
  return out;
}

function resolveFileName(pattern, record, vars, columnIndex, ordinal, strict, recordIndex) {
  let raw;
  if (typeof pattern === 'function') {
    raw = pattern(record, ordinal - 1, { index: ordinal, vars });
    if (typeof raw !== 'string') {
      throw batchError('ERR_BATCH_FILENAME', `wordfold: name function must return a string for record ${ordinal}, got ${raw === null ? 'null' : typeof raw}`);
    }
  } else {
    const source = pattern ?? 'document-${index}.docx';
    raw = source.replace(PLACEHOLDER, (match, a, b) => {
      const field = a ?? b;
      if (field === LOOP_MARKER) return '';
      const resolved = resolveValue(field, record, vars, columnIndex);
      if (resolved.found) return resolved.text;
      if (field === 'index') return String(ordinal).padStart(4, '0');
      if (strict) {
        throw batchError(
          'ERR_TEMPLATE_MISSING_FIELD',
          `wordfold: record ${recordIndex + 1} has no value for field "${field}" used in the file name pattern (strict mode)`,
        );
      }
      return '';
    });
  }
  return sanitizeFileName(raw, ordinal);
}

/**
 * Render a template once per record and write one .docx per record into `outDir`.
 *
 * All placeholders (`${field}` / `{{ field }}`) in the template are filled from the record, then
 * from `vars`. Placeholders inside table rows are ordinary fields here — there is no row loop.
 * Missing fields render as "" (or throw `ERR_TEMPLATE_MISSING_FIELD` with `strict: true`).
 *
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} template
 * @param {Iterable|AsyncIterable<object|Array>} records
 * @param {{
 *   outDir: string,
 *   name?: string|((record: object|Array, index: number, info: {index: number, vars: object|null}) => string),
 *   columns?: string[],
 *   vars?: object,
 *   strict?: boolean,
 *   skipErrors?: boolean,
 *   overwrite?: boolean,
 *   manifest?: boolean,
 *   compress?: boolean,
 *   level?: number,
 *   mtime?: Date,
 * }} options
 * @returns {Promise<{
 *   outDir: string, count: number, fields: string[],
 *   files: Array<{index: number, name: string, file: string, bytes: number, sha256: string, values: object}>,
 *   errors: Array<{index: number, error: {code: string|null, message: string}}>,
 *   manifest: string|null,
 * }>}
 */
export async function renderEach(template, records, options = {}) {
  const {
    outDir,
    name: namePattern,
    columns,
    strict = false,
    skipErrors = false,
    overwrite = true,
    manifest = true,
    compress = true,
    level = 1,
    mtime,
  } = options;
  const vars = options.vars ?? null;
  if (!outDir) throw new TypeError('wordfold: renderEach requires an `outDir`');
  if (columns !== undefined && !Array.isArray(columns)) throw new TypeError('wordfold: columns must be an array of field names');
  if (namePattern !== undefined && typeof namePattern !== 'string' && typeof namePattern !== 'function') {
    throw new TypeError('wordfold: name must be a string pattern or a function');
  }
  if (vars !== null && (typeof vars !== 'object' || Array.isArray(vars))) throw new TypeError('wordfold: vars must be an object');
  if (!records || typeof records === 'string' || (typeof records[Symbol.asyncIterator] !== 'function' && typeof records[Symbol.iterator] !== 'function')) {
    throw new TypeError('wordfold: records must be an iterable or async iterable');
  }
  const dirAbs = resolve(outDir);
  const materialized = await materialize(template);
  const templatePath = materialized.path;
  const tmpDir = mkdtempSync(join(tmpdir(), 'wordfold-batch-'));
  const createdFiles = [];
  let manifestPath = null;
  let manifestWritten = false;
  let finished = false;

  try {
    const format = detectFormat(templatePath);
    if (!isSupportedFormat(format)) throw batchError('ERR_UNSUPPORTED_FORMAT', unsupportedFormatMessage(templatePath, format));

    const mainEntry = await resolveMainEntry(templatePath);
    const auxParts = await listRelatedParts(templatePath, mainEntry, ['header', 'footer', 'footnotes', 'endnotes']);
    const targetNames = new Set([mainEntry, ...auxParts]);

    // Pass 1: read the template once. Keep every entry (bounded by the template file), and compile
    // the XML parts that may contain placeholders into chunks.
    const entries = [];
    const byName = new Map();
    await scanZip(templatePath, (entryName, chunk, final) => {
      let entry = byName.get(entryName);
      if (!entry) {
        entry = { name: entryName, chunks: [], final: false };
        byName.set(entryName, entry);
        entries.push(entry);
      }
      if (chunk && chunk.length) entry.chunks.push(Buffer.from(chunk));
      if (final) entry.final = true;
    });
    if (!byName.has(mainEntry)) throw batchError('ERR_TEMPLATE_PARTS', `wordfold: template has no main document part (${mainEntry})`);

    const fields = [];
    const fieldSet = new Set();
    const parts = [];
    const decoder = new TextDecoder('utf-8');
    for (const entry of entries) {
      entry.data = entry.chunks.length === 1 ? entry.chunks[0] : Buffer.concat(entry.chunks);
      entry.chunks = null;
      if (!targetNames.has(entry.name)) continue;
      const xml = decoder.decode(entry.data);
      const compiled = compileRow(xml);
      if (!compiled) continue;
      const realFields = compiled.fields.filter((f) => {
        if (f === LOOP_MARKER) return false;
        return true;
      });
      if (!realFields.length) continue;
      entry.compiled = compiled;
      parts.push(entry.name);
      for (const field of realFields) {
        if (!fieldSet.has(field)) {
          fieldSet.add(field);
          fields.push(field);
        }
      }
    }
    if (!fields.length) {
      throw batchError(
        'ERR_NO_TEMPLATE_FIELD',
        'wordfold: the template has no placeholders (${field} or {{ field }}) in the body, headers, footers, footnotes or endnotes',
      );
    }

    // Compress the unchanged entries once; every output copies the ready bytes.
    for (const entry of entries) {
      if (!entry.compiled) entry.encoded = encodeEntry(entry.name, entry.data, { compress, level });
    }

    const columnIndex = columns ? new Map(columns.map((c, i) => [String(c), i])) : null;
    mkdirSync(dirAbs, { recursive: true });
    if (manifest) manifestPath = join(dirAbs, 'manifest.json');

    const usedNames = new Set();
    const files = [];
    const errors = [];
    let ordinal = 0;

    for await (const record of records) {
      ordinal++;
      if (record === null || typeof record !== 'object') {
        throw batchError(
          'ERR_TEMPLATE_RECORD',
          `wordfold: each record must be an object (or an array when \`columns\` is given), got ${record === null ? 'null' : typeof record} (record ${ordinal})`,
        );
      }
      let fileName = null;
      let fileAbs = null;
      let zip = null;
      let startedOutput = false;
      try {
        fileName = resolveFileName(namePattern, record, vars, columnIndex, ordinal, strict, ordinal - 1);
        if (usedNames.has(fileName.toLowerCase())) {
          const stem = fileName.slice(0, -5);
          let n = 2;
          let candidate;
          do {
            candidate = `${stem}-${n++}.docx`;
          } while (usedNames.has(candidate.toLowerCase()));
          fileName = candidate;
        }
        fileAbs = join(dirAbs, fileName);
        if (!fileAbs.startsWith(dirAbs + sep)) throw batchError('ERR_BATCH_FILENAME', `wordfold: refusing to write outside outDir: ${fileName}`);
        if (resolve(fileAbs) === resolve(templatePath)) throw batchError('ERR_BATCH_FILENAME', 'wordfold: output file would overwrite the template');
        if (!overwrite && existsSync(fileAbs)) {
          throw batchError('ERR_BATCH_EXISTS', `wordfold: ${fileAbs} already exists (pass overwrite:true / --overwrite to replace it)`);
        }

        // Render the placeholder-bearing parts for this record, then write the zip.
        const renderedParts = new Map();
        const values = {};
        for (const entryName of parts) {
          const entry = byName.get(entryName);
          const xml = renderCompiled(entry.compiled, record, vars, columnIndex, strict, ordinal - 1, fileName);
          renderedParts.set(entryName, encodeEntry(entryName, Buffer.from(xml, 'utf8'), { compress, level }));
        }
        for (const field of fields) values[field] = resolveValue(field, record, vars, columnIndex).text;

        startedOutput = true;
        zip = new ZipWriter(fileAbs, { compress, level, mtime });
        for (const entry of entries) {
          zip.writeRaw(entry.name, renderedParts.get(entry.name) ?? entry.encoded);
        }
        const summary = zip.end();
        zip = null;
        startedOutput = false;
        usedNames.add(fileName.toLowerCase());
        createdFiles.push(fileAbs);
        files.push({
          index: ordinal,
          name: fileName,
          file: fileAbs,
          bytes: summary.bytes,
          sha256: summary.sha256,
          values,
        });
      } catch (err) {
        if (zip) {
          try {
            zip.abort();
          } catch {
            /* ignore */
          }
        }
        if (startedOutput && fileAbs) {
          try {
            rmSync(fileAbs, { force: true });
          } catch {
            /* ignore */
          }
        }
        if (skipErrors) {
          errors.push({
            index: ordinal,
            file: fileName ?? null,
            error: { code: err.code ?? null, message: err.message },
          });
          continue;
        }
        throw err;
      }
    }

    if (manifest && manifestPath) {
      const doc = {
        format: 'wordfold-batch/1',
        createdAt: new Date().toISOString(),
        template: basename(templatePath),
        documents: files.length,
        fields,
        files: files.map((f) => ({
          index: f.index,
          file: f.name,
          bytes: f.bytes,
          sha256: f.sha256,
          values: f.values,
        })),
        errors,
      };
      writeFileSync(manifestPath, `${JSON.stringify(doc, null, 2)}\n`);
      manifestWritten = true;
    }
    finished = true;
    return {
      outDir: dirAbs,
      count: files.length,
      fields,
      files,
      errors,
      manifest: manifest && manifestPath ? manifestPath : null,
    };
  } finally {
    if (!finished) {
      // Fail-fast: remove every document this call wrote (and a manifest if we got that far).
      for (const file of createdFiles) {
        try {
          rmSync(file, { force: true });
        } catch {
          /* ignore */
        }
      }
      if (manifestPath && manifestWritten) {
        try {
          rmSync(manifestPath, { force: true });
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

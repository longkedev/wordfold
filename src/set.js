// Multi-part document sets: write rows into automatically split docx parts + a manifest,
// read them back as one ordered row stream, verify, locate and merge.

import { createHash } from 'node:crypto';
import { createReadStream, mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { ZipWriter, scanZip } from './zip.js';
import { readRows, resolveMainEntry } from './reader.js';
import { DocxWriter, DOC_PROLOG, DOC_EPILOG, writePackageHeader } from './writer.js';

const decoder = new TextDecoder('utf-8');
const MANIFEST_FORMAT = 'wordfold/1';

export function loadManifest(manifestPath) {
  const manifest = JSON.parse(readFileSync(manifestPath, 'utf8'));
  if (!manifest || manifest.format !== MANIFEST_FORMAT) {
    throw new Error(`wordfold: ${manifestPath} is not a ${MANIFEST_FORMAT} manifest`);
  }
  if (!Array.isArray(manifest.parts)) throw new Error(`wordfold: ${manifestPath} has no parts array`);
  return manifest;
}

function toIterator(rows) {
  if (rows && typeof rows[Symbol.asyncIterator] === 'function') return rows[Symbol.asyncIterator]();
  if (rows && typeof rows[Symbol.iterator] === 'function' && typeof rows !== 'string') return rows[Symbol.iterator]();
  throw new TypeError('wordfold: rows must be an iterable or async iterable of arrays');
}

/**
 * Map a global 0-based data row index back to its part and table row number.
 *
 * @returns {{ part: string, fileIndex: number, tableIndex: number, rowNumber: number }|null}
 *   `rowNumber` is the 1-based row position inside the part's table, counting the header row
 *   when the set has one (so with a header the first data row is row 2).
 */
export function locateRow(manifestOrPath, index) {
  const manifest = typeof manifestOrPath === 'string' ? loadManifest(manifestOrPath) : manifestOrPath;
  for (let i = 0; i < manifest.parts.length; i++) {
    const part = manifest.parts[i];
    if (index >= part.startIndex && index < part.startIndex + part.rows) {
      return {
        part: part.file,
        fileIndex: i + 1,
        tableIndex: 0,
        rowNumber: (part.firstDataRow ?? 1) + (index - part.startIndex),
      };
    }
  }
  return null;
}

export async function sha256File(filePath) {
  const hash = createHash('sha256');
  for await (const chunk of createReadStream(filePath, { highWaterMark: 1 << 20 })) hash.update(chunk);
  return hash.digest('hex');
}

/**
 * Write rows into automatically split docx parts plus manifest.json in `outDir`.
 *
 * Each part is one docx with an optional heading (`partHeading` with `{n}`, else `title`), an
 * optional repeated header row, and one table holding at most `rowsPerFile` data rows.
 *
 * @param {Iterable|AsyncIterable<Array>} rows
 * @param {{ outDir: string, rowsPerFile?: number, header?: string[], columns?: number,
 *           title?: string, partHeading?: string, prefix?: string, compress?: boolean,
 *           level?: number }} options
 * @returns {Promise<object>} the manifest
 */
export async function writeSet(rows, options = {}) {
  const {
    outDir,
    rowsPerFile = 100_000,
    header = null,
    columns,
    title = null,
    partHeading = null,
    prefix = 'part-',
    compress = true,
    level = 1,
  } = options;
  if (!outDir) throw new Error('wordfold: writeSet requires `outDir`');
  if (!Number.isInteger(rowsPerFile) || rowsPerFile < 1) throw new Error('wordfold: rowsPerFile must be a positive integer');
  if (header !== null && header !== undefined && !Array.isArray(header)) throw new TypeError('wordfold: header must be an array');
  const hasHeader = Array.isArray(header) && header.length > 0;
  const iterator = toIterator(rows);

  mkdirSync(outDir, { recursive: true });
  const parts = [];
  const created = [];
  let pending = await iterator.next();
  let partNo = 0;
  let startIndex = 0;
  try {
    // Zero data rows but a header: still write one part containing just the header.
    while (!pending.done || (partNo === 0 && hasHeader)) {
      partNo++;
      const file = `${prefix}${String(partNo).padStart(4, '0')}.docx`;
      const filePath = join(outDir, file);
      created.push(filePath);
      const writer = new DocxWriter(filePath, { compress, level });
      let rowsInPart = 0;
      try {
        writer.begin();
        if (partHeading) writer.heading(String(partHeading).replace(/\{n\}/g, String(partNo)), 1);
        else if (title) writer.heading(String(title), 1);
        writer.beginTable({ columns, header: hasHeader ? header : undefined });
        while (!pending.done && rowsInPart < rowsPerFile) {
          writer.row(pending.value);
          rowsInPart++;
          pending = await iterator.next();
        }
        writer.endTable();
        const result = writer.end();
        parts.push({
          file,
          bytes: result.bytes,
          sha256: result.sha256,
          rows: rowsInPart,
          startIndex,
          firstDataRow: hasHeader ? 2 : 1,
        });
      } catch (err) {
        writer.abort();
        throw err;
      }
      startIndex += rowsInPart;
    }
  } catch (err) {
    // No manifest was written: remove every part we created so a retry starts clean.
    for (const filePath of created) {
      try {
        rmSync(filePath, { force: true });
      } catch {
        /* ignore */
      }
    }
    throw err;
  }

  const manifest = {
    format: MANIFEST_FORMAT,
    createdAt: new Date().toISOString(),
    title: title ?? null,
    hasHeader,
    header: hasHeader ? header : null,
    totalRows: startIndex,
    parts,
  };
  writeFileSync(join(outDir, 'manifest.json'), `${JSON.stringify(manifest, null, 2)}\n`);
  return manifest;
}

/**
 * Stream all parts of a manifest as one logical sequence of rows.
 *
 * @param {string|object} manifestOrPath
 * @param {{ verify?: boolean, baseDir?: string, skipHeader?: boolean, readOptions?: object }} [options]
 * @returns {AsyncGenerator<{ index: number, rowNumber: number, values: string[], part: string, fileIndex: number }>}
 */
export async function* importSet(manifestOrPath, options = {}) {
  const manifest = typeof manifestOrPath === 'string' ? loadManifest(manifestOrPath) : manifestOrPath;
  if (!manifest || manifest.format !== MANIFEST_FORMAT) throw new Error(`wordfold: not a ${MANIFEST_FORMAT} manifest`);
  const baseDir = options.baseDir ?? (typeof manifestOrPath === 'string' ? dirname(resolve(manifestOrPath)) : process.cwd());
  const skipHeader = options.skipHeader ?? manifest.hasHeader ?? false;

  for (let i = 0; i < manifest.parts.length; i++) {
    const part = manifest.parts[i];
    const filePath = join(baseDir, part.file);
    if (options.verify) {
      const digest = await sha256File(filePath);
      if (part.sha256 && digest !== part.sha256) throw new Error(`wordfold: ${part.file} failed sha256 verification`);
    }
    let localIndex = 0;
    for await (const row of readRows(filePath, { table: 0, ...options.readOptions })) {
      if (skipHeader && row.rowNumber === 1) continue;
      yield {
        index: part.startIndex + localIndex,
        rowNumber: row.rowNumber,
        values: row.values,
        part: part.file,
        fileIndex: i + 1,
      };
      localIndex++;
    }
  }
}

/**
 * Verify a manifest on disk: file existence, byte size, sha256, index continuity and
 * (unless `checkRows: false`) that each part really contains the recorded number of rows.
 * Returns a list of problems; empty means the set is consistent.
 */
export async function verifySet(manifestOrPath, options = {}) {
  const manifest = typeof manifestOrPath === 'string' ? loadManifest(manifestOrPath) : manifestOrPath;
  if (!manifest || manifest.format !== MANIFEST_FORMAT) throw new Error(`wordfold: not a ${MANIFEST_FORMAT} manifest`);
  const baseDir = options.baseDir ?? (typeof manifestOrPath === 'string' ? dirname(resolve(manifestOrPath)) : process.cwd());
  const checkRows = options.checkRows !== false;
  const problems = [];
  let total = 0;
  let expected = 0;

  for (const part of manifest.parts) {
    const filePath = join(baseDir, part.file);
    let size;
    try {
      size = statSync(filePath).size;
    } catch {
      problems.push(`${part.file}: missing`);
      expected += part.rows ?? 0;
      total += part.rows ?? 0;
      continue;
    }
    if (part.bytes !== undefined && size !== part.bytes) problems.push(`${part.file}: size ${size} != ${part.bytes}`);
    if (part.sha256) {
      const digest = await sha256File(filePath);
      if (digest !== part.sha256) problems.push(`${part.file}: sha256 mismatch`);
    }
    if (part.startIndex !== undefined && part.startIndex !== expected) {
      problems.push(`${part.file}: startIndex ${part.startIndex} != ${expected}`);
    }
    if (checkRows) {
      let count = 0;
      try {
        for await (const _row of readRows(filePath, { table: 0 })) count++;
        const dataRows = manifest.hasHeader ? Math.max(0, count - 1) : count;
        if (dataRows !== part.rows) problems.push(`${part.file}: rows ${dataRows} != ${part.rows}`);
      } catch (err) {
        problems.push(`${part.file}: unreadable (${err.message})`);
      }
    }
    expected += part.rows ?? 0;
    total += part.rows ?? 0;
  }
  if (manifest.totalRows !== undefined && total !== manifest.totalRows) {
    problems.push(`totalRows ${total} != ${manifest.totalRows}`);
  }
  return problems;
}

function bodyCopier(push) {
  let phase = 0; // 0 = before <w:body>, 1 = copying body, 2 = done (skipping the final sectPr)
  let buf = '';
  return {
    feed(text) {
      if (phase === 2 || !text) return;
      buf += text;
      if (phase === 0) {
        const i = buf.indexOf('<w:body>');
        if (i === -1) {
          if (buf.length > 32) buf = buf.slice(-32);
          return;
        }
        buf = buf.slice(i + 8);
        phase = 1;
      }
      const i = buf.indexOf('<w:sectPr');
      if (i === -1) {
        if (buf.length > 16) {
          push(buf.slice(0, buf.length - 9));
          buf = buf.slice(buf.length - 9);
        }
      } else {
        if (i > 0) push(buf.slice(0, i));
        buf = '';
        phase = 2;
      }
    },
    finish() {
      if (phase !== 2) throw new Error('document part has no <w:body>…<w:sectPr>');
    },
  };
}

/**
 * Merge the parts of a wordfold/1 set back into one docx, streaming body XML of each part
 * straight into the output zip. Parts written by writeSet share the same styles, so the
 * merge is lossless for the content wordfold writes (headings, paragraphs, tables).
 * A page break is inserted between consecutive parts unless `pageBreak: false`.
 *
 * @param {string|object} manifestOrPath
 * @param {string} out
 * @param {{ baseDir?: string, verify?: boolean, pageBreak?: boolean, compress?: boolean, level?: number }} [options]
 */
export async function mergeSet(manifestOrPath, out, options = {}) {
  const manifest = typeof manifestOrPath === 'string' ? loadManifest(manifestOrPath) : manifestOrPath;
  if (!manifest || manifest.format !== MANIFEST_FORMAT) throw new Error(`wordfold: not a ${MANIFEST_FORMAT} manifest`);
  if (!out) throw new Error('wordfold: mergeSet requires an output file path');
  const baseDir = options.baseDir ?? (typeof manifestOrPath === 'string' ? dirname(resolve(manifestOrPath)) : process.cwd());
  const pageBreak = options.pageBreak !== false;
  const compress = options.compress ?? true;
  const level = options.level ?? 1;

  if (options.verify !== false) {
    for (const part of manifest.parts) {
      const filePath = join(baseDir, part.file);
      let size;
      try {
        size = statSync(filePath).size;
      } catch {
        throw new Error(`wordfold: ${part.file} is missing`);
      }
      if (part.bytes !== undefined && size !== part.bytes) {
        throw new Error(`wordfold: ${part.file} size mismatch (${size} != ${part.bytes})`);
      }
      if (part.sha256) {
        const digest = await sha256File(filePath);
        if (digest !== part.sha256) throw new Error(`wordfold: ${part.file} failed sha256 verification`);
      }
    }
  }

  const zip = new ZipWriter(out, { compress, level });
  let finished = false;
  try {
    writePackageHeader(zip);
    const push = zip.beginEntry('word/document.xml');
    let pending = DOC_PROLOG;
    const emit = (xml) => {
      if (!xml) return;
      pending += xml;
      if (pending.length >= 1 << 18) {
        push(pending, false);
        pending = '';
      }
    };
    let first = true;
    for (const part of manifest.parts) {
      const filePath = join(baseDir, part.file);
      if (!first && pageBreak) emit('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
      first = false;
      const mainEntry = await resolveMainEntry(filePath);
      const copier = bodyCopier(emit);
      await scanZip(
        filePath,
        (name, chunk, isFinal) => {
          if (chunk && chunk.length) copier.feed(decoder.decode(chunk, { stream: !isFinal }));
        },
        { only: (name) => name === mainEntry },
      );
      copier.finish();
    }
    emit(DOC_EPILOG);
    push(pending, true);
    pending = '';
    const result = zip.end();
    finished = true;
    return { file: result.file, bytes: result.bytes, sha256: result.sha256, parts: manifest.parts.length, rows: manifest.totalRows ?? 0 };
  } finally {
    if (!finished) {
      try {
        zip.abort();
      } catch {
        /* ignore */
      }
      try {
        rmSync(out, { force: true });
      } catch {
        /* ignore */
      }
    }
  }
}

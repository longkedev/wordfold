// Identify what a Word-looking file actually is, by magic bytes (and, for zip containers,
// the central directory) — never by file extension. Old systems routinely ship .doc files
// that are really RTF, HTML or plain XML; some ship .docx that are ODT or plain zip.
//
// This exists so a wrong input fails with an actionable message instead of
// "wordfold: file has no <w:body>".

import { closeSync, fstatSync, openSync, readSync } from 'node:fs';
import { inflateRawSync } from 'node:zlib';

const OLE2 = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const EOCD_SIG = 0x06054b50; // PK\x05\x06
const CDFH_SIG = 0x02014b50; // PK\x01\x02

function readAt(fd, position, length) {
  const buf = Buffer.alloc(length);
  const read = readSync(fd, buf, 0, length, position);
  return read === length ? buf : buf.subarray(0, read);
}

/** Central directory entries: name + location, no decompression involved. */
function zipEntries(fd, size) {
  const tailLen = Math.min(size, 65_560);
  const tail = readAt(fd, size - tailLen, tailLen);
  let eocd = -1;
  for (let i = tail.length - 22; i >= 0; i--) {
    if (tail.readUInt32LE(i) === EOCD_SIG) {
      eocd = i;
      break;
    }
  }
  if (eocd === -1) return null;
  const cdSize = tail.readUInt32LE(eocd + 12);
  const cdOffset = tail.readUInt32LE(eocd + 16);
  if (cdOffset === 0xffffffff || cdSize === 0xffffffff || cdOffset + cdSize > size || cdSize > 4 << 20) {
    return null; // zip64 or absurd directory: caller falls back to "zip"
  }
  const cd = readAt(fd, cdOffset, cdSize);
  const entries = [];
  let p = 0;
  while (p + 46 <= cd.length && cd.readUInt32LE(p) === CDFH_SIG) {
    const nameLen = cd.readUInt16LE(p + 28);
    const extraLen = cd.readUInt16LE(p + 30);
    const commentLen = cd.readUInt16LE(p + 32);
    entries.push({
      name: cd.toString('utf8', p + 46, p + 46 + nameLen),
      method: cd.readUInt16LE(p + 10),
      compSize: cd.readUInt32LE(p + 20),
      offset: cd.readUInt32LE(p + 42),
    });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

/** Inflate one small entry from the central directory (used for `_rels/.rels`, `mimetype`). */
function readZipEntry(fd, entry) {
  const lh = readAt(fd, entry.offset, 30);
  if (lh.length < 30 || lh.readUInt32LE(0) !== 0x04034b50) return null;
  const nameLen = lh.readUInt16LE(26);
  const extraLen = lh.readUInt16LE(28);
  const data = readAt(fd, entry.offset + 30 + nameLen + extraLen, entry.compSize);
  try {
    if (entry.method === 0) return data;
    if (entry.method === 8) return inflateRawSync(data);
  } catch {
    return null;
  }
  return null;
}

/** Absolute zip paths can carry a leading slash (`/word/document.xml`); normalise. */
function normPath(p) {
  return p.replace(/\\/g, '/').replace(/^\/+/, '');
}

/**
 * Read the package-level officeDocument relationship target from `_rels/.rels`.
 * Returns the target path (e.g. `word/document.xml`) or null.
 */
function officeDocumentTarget(fd, entries) {
  const rootRels = entries.find((e) => e.name === '_rels/.rels');
  if (!rootRels) return null;
  const buf = readZipEntry(fd, rootRels);
  if (!buf) return null;
  const xml = buf.toString('utf8');
  const re = /<Relationship\b([^>]*?)\/?>/g;
  let match;
  while ((match = re.exec(xml)) !== null) {
    const attrs = match[1];
    const type = /\bType="([^"]*)"/.exec(attrs)?.[1] ?? '';
    const target = /\bTarget="([^"]*)"/.exec(attrs)?.[1];
    if (target && type.toLowerCase().endsWith('/officedocument')) return normPath(target);
  }
  return null;
}

/** What kind of OOXML (or ODF / generic zip) package is inside? */
function classifyZip(fd, entries) {
  if (!entries) return 'zip';
  const names = entries.map((e) => e.name);
  const set = new Set(names);
  const hasVba = names.some((n) => n.endsWith('vbaProject.bin'));

  const target = officeDocumentTarget(fd, entries);
  if (target) {
    const lower = target.toLowerCase();
    if (lower.endsWith('.bin')) return 'xlsb';
    if (lower.endsWith('.xml')) {
      if (/(^|\/)word\/document\d*\.xml$/.test(lower) || /(^|\/)word\/document\.xml$/.test(lower)) return hasVba ? 'docm' : 'docx';
      if (lower.includes('xl/')) return hasVba ? 'xlsm' : 'xlsx';
      if (lower.includes('ppt/')) return hasVba ? 'pptm' : 'pptx';
    }
  }

  if (set.has('word/document.xml')) return hasVba ? 'docm' : 'docx';
  if (names.some((n) => /^word\/document\d+\.xml$/.test(n))) return hasVba ? 'docm' : 'docx';
  if (set.has('xl/workbook.xml')) return hasVba ? 'xlsm' : 'xlsx';
  if (set.has('xl/workbook.bin')) return 'xlsb';
  if (set.has('ppt/presentation.xml')) return hasVba ? 'pptm' : 'pptx';

  // OpenDocument: a stored `mimetype` entry names the exact flavour.
  const mime = entries.find((e) => e.name === 'mimetype');
  if (mime && set.has('content.xml')) {
    const raw = readZipEntry(fd, mime);
    const type = raw ? raw.toString('utf8').trim() : '';
    if (type.includes('opendocument.text')) return 'odt';
    if (type.includes('opendocument.spreadsheet')) return 'ods';
    if (type.includes('opendocument.presentation')) return 'odp';
    return 'odf';
  }
  if (set.has('content.xml') && set.has('styles.xml')) return 'odf';
  return 'zip';
}

function classifyOle2(fd, size) {
  // OLE2 holds .doc, .xls and .ppt alike; the directory stores stream names as UTF-16LE.
  // Scanning the first 64KB is a heuristic (directory sectors usually sit near the start).
  const probe = readAt(fd, 0, Math.min(size, 64 << 10));
  const needles = [
    ['WordDocument', Buffer.from('W\0o\0r\0d\0D\0o\0c\0u\0m\0e\0n\0t\0', 'latin1')],
    ['Workbook', Buffer.from('W\0o\0r\0k\0b\0o\0o\0k\0', 'latin1')],
    ['Book', Buffer.from('B\0o\0o\0k\0', 'latin1')],
    ['PowerPoint Document', Buffer.from('P\0o\0w\0e\0r\0P\0o\0i\0n\0t\0 \0D\0o\0c\0u\0m\0e\0n\0t\0', 'latin1')],
  ];
  for (const [kind, needle] of needles) {
    if (probe.includes(needle)) {
      if (kind === 'WordDocument') return 'doc';
      if (kind === 'PowerPoint Document') return 'ppt';
      return 'xls';
    }
  }
  return 'ole2';
}

function classifyText(head) {
  const text = head.toString('utf8').replace(/^\uFEFF/, '').trimStart();
  if (text.startsWith('{\\rtf')) return 'rtf';
  if (text.startsWith('<')) {
    const lower = text.slice(0, 4096).toLowerCase();
    if (lower.includes('urn:schemas-microsoft-com:office:word')) return 'wordml';
    if (lower.startsWith('<?xml') || lower.startsWith('<!doctype') || lower.includes('<html') || lower.includes('<table')) return 'html';
    return 'xml';
  }
  if (text.includes('<!doctype html') || text.includes('<html')) return 'html';
  return 'text';
}

/**
 * Detect the real format of a file.
 * @param {string} filePath
 * @returns {'docx'|'docm'|'doc'|'odt'|'rtf'|'html'|'wordml'|'xml'|'text'|'zip'|'ole2'|'xlsx'|'xlsm'|'xls'|'xlsb'|'pptx'|'pptm'|'ppt'|'ods'|'odp'|'odf'|'empty'|'binary'}
 */
export function detectFormat(filePath) {
  const fd = openSync(filePath, 'r');
  try {
    const size = fstatSync(fd).size;
    if (size === 0) return 'empty';
    const head = readAt(fd, 0, Math.min(size, 512));
    if (head.length >= 8 && head.subarray(0, 8).equals(OLE2)) return classifyOle2(fd, size);
    if (head.length >= 4 && head[0] === 0x50 && head[1] === 0x4b) {
      // PK\x03\x04 (local header), PK\x05\x06 (empty archive), PK\x07\x08 (spanned)
      return classifyZip(fd, zipEntries(fd, size));
    }
    if (head.includes(0)) return 'binary';
    return classifyText(head);
  } finally {
    closeSync(fd);
  }
}

const SUPPORTED = new Set(['docx', 'docm']);

/** Formats wordfold accepts for reading (docm is plain OOXML + a macro part we ignore). */
export function isSupportedFormat(format) {
  return SUPPORTED.has(format);
}

/** Human explanation for a rejected file; the caller throws it as an Error. */
export function unsupportedFormatMessage(filePath, format) {
  switch (format) {
    case 'doc':
    case 'ole2':
      return (
        `${filePath} is a legacy Word 97-2003 binary (${format === 'doc' ? 'BIFF/WordDocument .doc' : 'OLE2 compound file'}), which wordfold does not read. ` +
        `A .doc is a single binary stream (no XML, no bounded-memory access). ` +
        `Convert it once: \`soffice --headless --convert-to docx --outdir out ${filePath}\`, then pass the .docx.`
      );
    case 'odt':
    case 'odf':
      return (
        `${filePath} is an OpenDocument text file (.odt), not OOXML. ` +
        `Convert it once: \`soffice --headless --convert-to docx --outdir out ${filePath}\`.`
      );
    case 'rtf':
    case 'html':
    case 'wordml':
    case 'xml':
    case 'text':
      return (
        `${filePath} is really ${format.toUpperCase()} (old systems often export "Word" files this way), not a zip-based .docx. ` +
        `Open it in Word/LibreOffice and save as .docx, or convert: \`soffice --headless --convert-to docx ${filePath}\`.`
      );
    case 'xlsx':
    case 'xlsm':
    case 'xls':
    case 'xlsb':
    case 'ods':
      return `${filePath} is a spreadsheet (${format}), not a Word document. Use sheetfold for spreadsheets.`;
    case 'pptx':
    case 'pptm':
    case 'ppt':
    case 'odp':
      return `${filePath} is a presentation (${format}), not a Word document.`;
    case 'empty':
      return `${filePath} is empty.`;
    case 'zip':
      return `${filePath} is a zip archive but not a Word document (no word/document.xml, and _rels/.rels does not point at one).`;
    case 'binary':
      return `${filePath} is binary data that matches no known document format.`;
    default:
      return `${filePath} has an unsupported format (${format}). wordfold reads .docx and .docm.`;
  }
}

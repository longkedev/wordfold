// Minimal streaming .xlsx reader: one worksheet as a header row + string rows.
//
// Only what a data-driven document needs: cell values (shared strings, inline strings, numbers,
// booleans, error literals, cached formula results) and date conversion. Formatting, formulas,
// merged cells and multiple sheets are out of scope — a spreadsheet is read as a table, the same
// way CSV is. Everything is read from the zip on the fly: shared strings and cell styles are
// small and loaded once; the worksheet XML is streamed row by row.

import { createReadStream } from 'node:fs';
import { posix } from 'node:path';
import { Unzip, UnzipInflate } from 'fflate';
import { readZipEntryText } from './zip.js';
import { columnIndex, columnName, decodeText, decodeXml, getAttr } from './xml.js';

// Built-in number formats that Excel renders as dates/times (ECMA-376 §18.8.30 + CJK ids).
const BUILTIN_DATE_IDS = new Set([
  14, 15, 16, 17, 18, 19, 20, 21, 22,
  27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
  45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58,
]);

const BUILTIN_CODES = {
  14: 'yyyy-mm-dd',
  18: 'h:mm am/pm',
  19: 'h:mm:ss am/pm',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'yyyy-mm-dd h:mm',
  45: 'mm:ss',
  46: '[h]:mm:ss',
};

function xmlError(code, message) {
  const err = new Error(message);
  err.code = code;
  return err;
}

function unescapeAttr(value) {
  return decodeXml(value);
}

/**
 * Parse workbook.xml + its rels: sheet names and their worksheet paths, plus the 1904 date flag.
 * @param {string} filePath
 */
export async function readWorkbookInfo(filePath) {
  let workbook;
  try {
    workbook = await readZipEntryText(filePath, 'xl/workbook.xml');
  } catch (err) {
    throw xmlError('ERR_XLSX', `wordfold: cannot read xl/workbook.xml from ${filePath}: ${err.message}`);
  }
  if (!workbook) {
    throw xmlError('ERR_XLSX', `${filePath} is not an .xlsx workbook (no xl/workbook.xml); save it as .xlsx/.xlsm or CSV.`);
  }
  const date1904 = /<workbookPr\b[^>]*\bdate1904="(?:1|true)"/i.test(workbook);
  let rels = '';
  try {
    rels = await readZipEntryText(filePath, 'xl/_rels/workbook.xml.rels');
  } catch {
    /* optional; fall back to sheetN.xml */
  }
  const targets = new Map();
  for (const m of rels.matchAll(/<Relationship\b([^>]*?)\/?>/g)) {
    const attrs = m[1];
    const id = getAttr(attrs, 'Id');
    const target = getAttr(attrs, 'Target');
    if (id && target) targets.set(id, target);
  }
  const sheets = [];
  let fallback = 0;
  for (const m of workbook.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
    const attrs = m[1];
    const name = unescapeAttr(getAttr(attrs, 'name') ?? '');
    const rid = getAttr(attrs, 'r:id') ?? /\b\w+:id="([^"]*)"/.exec(attrs)?.[1];
    let target = rid ? targets.get(unescapeAttr(rid)) : undefined;
    if (!target) target = `worksheets/sheet${++fallback}.xml`;
    target = target.replace(/\\/g, '/');
    const path = target.startsWith('/') ? target.slice(1) : posix.normalize(posix.join('xl', target));
    sheets.push({ name, path });
  }
  if (!sheets.length) throw xmlError('ERR_XLSX', `${filePath}: workbook.xml lists no sheets`);
  return { sheets, date1904 };
}

function stripPhonetic(xml) {
  return xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
}

/** Collect the text of a shared-string item / inline string: all `<t>` runs joined. */
function collectText(xml) {
  let out = '';
  const body = stripPhonetic(xml);
  for (const m of body.matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)) {
    if (m[1] !== undefined) out += decodeText(m[1]);
  }
  return out;
}

async function loadSharedStrings(filePath) {
  let xml = '';
  try {
    xml = await readZipEntryText(filePath, 'xl/sharedStrings.xml');
  } catch {
    return [];
  }
  const out = [];
  for (const m of xml.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)) {
    out.push(m[1] === undefined ? '' : collectText(m[1]));
  }
  return out;
}

/** Strip literals and bracket sections from a number format code for token detection. */
function cleanFormatCode(code) {
  return String(code)
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[[^\]]*\]/g, (m) => (/^\[(?:h+|m+|s+)\]$/i.test(m) ? '0' : ''))
    .replace(/[_*]./g, '');
}

function isDateFormatCode(code) {
  if (!code) return false;
  return /[ymdhs]/i.test(cleanFormatCode(code)) || /am\/pm|a\/p|上午\/下午/i.test(code);
}

async function loadStyles(filePath) {
  let xml = '';
  try {
    xml = await readZipEntryText(filePath, 'xl/styles.xml');
  } catch {
    return { xfCodes: [], xfIsDate: [] };
  }
  const custom = new Map();
  const numFmtsStart = xml.indexOf('<numFmts');
  if (numFmtsStart !== -1) {
    const numFmtsEnd = xml.indexOf('</numFmts>', numFmtsStart);
    const block = xml.slice(numFmtsStart, numFmtsEnd === -1 ? undefined : numFmtsEnd);
    for (const m of block.matchAll(/<numFmt\b([^>]*?)\/?>/g)) {
      const id = Number(getAttr(m[1], 'numFmtId'));
      const code = getAttr(m[1], 'formatCode');
      if (Number.isFinite(id) && code !== undefined) custom.set(id, unescapeAttr(code));
    }
  }
  const codes = [];
  const isDate = [];
  const start = xml.indexOf('<cellXfs');
  if (start !== -1) {
    const end = xml.indexOf('</cellXfs>', start);
    const block = xml.slice(start, end === -1 ? undefined : end);
    // Skip the opening <cellXfs ...> tag itself.
    const bodyStart = block.indexOf('>') + 1;
    for (const m of block.slice(bodyStart).matchAll(/<xf\b([^>]*?)\/?>/g)) {
      const id = Number(getAttr(m[1], 'numFmtId') ?? 0);
      const code = custom.get(id) ?? BUILTIN_CODES[id];
      codes.push(code ?? null);
      isDate.push(custom.has(id) ? isDateFormatCode(code) : BUILTIN_DATE_IDS.has(id));
    }
  }
  return { xfCodes: codes, xfIsDate: isDate };
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

/**
 * Format an Excel serial date using a (subset of an) Excel number format code.
 * Falls back to ISO for unknown/unsupported codes.
 */
function formatSerial(serial, code, date1904) {
  const days = Math.floor(serial);
  const dayMs = Math.round((serial - days) * 86_400_000);
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  const d = new Date(epoch + days * 86_400_000 + dayMs);
  const Y = d.getUTCFullYear();
  const M = d.getUTCMonth() + 1;
  const D = d.getUTCDate();
  let h = d.getUTCHours();
  const mi = d.getUTCMinutes();
  const s = d.getUTCSeconds();
  const isoDate = `${String(Y).padStart(4, '0')}-${pad2(M)}-${pad2(D)}`;
  const isoTime = `${pad2(h)}:${pad2(mi)}:${pad2(s)}`;
  if (!code) {
    if (days === 0 && dayMs > 0) return isoTime;
    return dayMs > 0 ? `${isoDate} ${isoTime}` : isoDate;
  }
  const cleaned = cleanFormatCode(code);
  const hasDatePart = /[yd]/i.test(cleaned);
  const hasTimePart = /[hs]/i.test(cleaned) || /am\/pm|a\/p|上午\/下午/i.test(code);
  if (!hasDatePart && !hasTimePart) return dayMs > 0 ? `${isoDate} ${isoTime}` : isoDate;

  // Tokenize the format code.
  const tokens = [];
  for (let i = 0; i < code.length; ) {
    const ch = code[i];
    if (ch === '"') {
      let j = i + 1;
      let text = '';
      while (j < code.length && code[j] !== '"') text += code[j++];
      tokens.push({ type: 'lit', text });
      i = j + 1;
    } else if (ch === '\\' && i + 1 < code.length) {
      tokens.push({ type: 'lit', text: code[i + 1] });
      i += 2;
    } else if (ch === '_' || ch === '*') {
      i += 2; // spacing placeholders: drop
    } else if (ch === '[') {
      const close = code.indexOf(']', i);
      const body = close === -1 ? '' : code.slice(i + 1, close);
      i = close === -1 ? code.length : close + 1;
      if (/^h+$/i.test(body)) tokens.push({ type: 'elapsed', unit: 'h', len: body.length });
      else if (/^m+$/i.test(body)) tokens.push({ type: 'elapsed', unit: 'm', len: body.length });
      else if (/^s+$/i.test(body)) tokens.push({ type: 'elapsed', unit: 's', len: body.length });
    } else if (/[ymdhs]/i.test(ch)) {
      let j = i;
      while (j < code.length && code[j].toLowerCase() === ch.toLowerCase()) j++;
      tokens.push({ type: 'field', ch: ch.toLowerCase(), len: j - i });
      i = j;
    } else if (code.slice(i, i + 5).toLowerCase() === 'am/pm') {
      tokens.push({ type: 'ampm', len: 5 });
      i += 5;
    } else if (code.startsWith('上午/下午', i)) {
      tokens.push({ type: 'cnampm', len: 5 });
      i += 5;
    } else {
      tokens.push({ type: 'lit', text: ch });
      i += 1;
    }
  }
  const hasAmPm = tokens.some((t) => t.type === 'ampm' || t.type === 'cnampm');
  const displayHour = hasAmPm ? (h % 12 === 0 ? 12 : h % 12) : h;
  let out = '';
  for (let k = 0; k < tokens.length; k++) {
    const t = tokens[k];
    if (t.type === 'lit') {
      out += t.text;
    } else if (t.type === 'ampm') {
      out += h < 12 ? 'AM' : 'PM';
    } else if (t.type === 'cnampm') {
      out += h < 12 ? '上午' : '下午';
    } else if (t.type === 'elapsed') {
      const totalSec = Math.round(serial * 86_400);
      if (t.unit === 'h') out += String(Math.floor(totalSec / 3600)).padStart(t.len, '0');
      else if (t.unit === 'm') out += String(Math.floor(totalSec / 60)).padStart(t.len, '0');
      else out += String(totalSec % 60).padStart(t.len, '0');
    } else if (t.type === 'field') {
      // 'm' means minutes when the nearest non-literal neighbour is an hour or a second token.
      let prevField = null;
      for (let j = k - 1; j >= 0; j--) {
        if (tokens[j].type !== 'lit') {
          prevField = tokens[j];
          break;
        }
      }
      let nextField = null;
      for (let j = k + 1; j < tokens.length; j++) {
        if (tokens[j].type !== 'lit') {
          nextField = tokens[j];
          break;
        }
      }
      if (t.ch === 'y') out += t.len <= 2 ? pad2(Y % 100) : String(Y).padStart(4, '0');
      else if (t.ch === 'd') out += t.len >= 2 ? pad2(D) : String(D);
      else if (t.ch === 'h') out += t.len >= 2 ? pad2(displayHour) : String(displayHour);
      else if (t.ch === 's') out += t.len >= 2 ? pad2(s) : String(s);
      else if (t.ch === 'm') {
        const minute = !!((prevField && prevField.type === 'field' && prevField.ch === 'h') || (nextField && nextField.type === 'field' && nextField.ch === 's'));
        const value = minute ? mi : M;
        out += t.len >= 2 ? pad2(value) : String(value);
      }
    }
  }
  return out.length ? out : isoDate;
}

function extractTag(xml, tag) {
  const re = new RegExp(`<${tag}\\b[^>]*?(?:\\/>|>([\\s\\S]*?)<\\/${tag}>)`);
  const m = re.exec(xml);
  return m ? (m[1] ?? '') : undefined;
}

function parseRowXml(attrs, inner, shared, styles, date1904) {
  const values = [];
  let nextCol = 0;
  const re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  for (const m of inner.matchAll(re)) {
    const cellAttrs = m[1];
    const body = m[2] ?? '';
    const ref = getAttr(cellAttrs, 'r');
    let col = ref ? columnIndex(ref) : nextCol;
    if (!Number.isFinite(col) || col < 0) col = nextCol;
    nextCol = col + 1;
    const type = getAttr(cellAttrs, 't') ?? 'n';
    const styleIndex = Number(getAttr(cellAttrs, 's') ?? 0);
    let value = '';
    if (type === 'inlineStr') {
      const is = extractTag(body, 'is');
      value = is === undefined ? '' : collectText(is);
    } else {
      const rawV = extractTag(body, 'v');
      const v = rawV === undefined ? '' : decodeText(rawV);
      if (type === 's') {
        const index = Number(v);
        value = Number.isInteger(index) && index >= 0 ? (shared[index] ?? '') : '';
      } else if (type === 'b') {
        value = v === '1' || v.toLowerCase() === 'true' ? 'TRUE' : v === '0' || v.toLowerCase() === 'false' ? 'FALSE' : '';
      } else if (type === 'e') {
        value = v;
      } else if (type === 'str' || type === 'd') {
        value = v;
      } else {
        // numeric (or a formula with a cached number)
        if (v !== '' && styles.xfIsDate[styleIndex] && Number.isFinite(Number(v))) {
          value = formatSerial(Number(v), styles.xfCodes[styleIndex] ?? null, date1904);
        } else {
          value = v;
        }
      }
    }
    values[col] = value;
  }
  for (let i = 0; i < values.length; i++) if (values[i] === undefined) values[i] = '';
  return values;
}

/**
 * Stream every `<row>` of one worksheet as arrays of strings, in sheet order (header included).
 * @param {string} filePath
 * @param {string} sheetPath package path, e.g. xl/worksheets/sheet1.xml
 * @param {{ shared: string[], styles: object, date1904: boolean }} context
 */
async function* streamSheetRows(filePath, sheetPath, context) {
  const { shared, styles, date1904 } = context;
  const decoder = new TextDecoder('utf-8');
  let buffer = '';
  let failure = null;
  const queue = [];

  // Pull complete `<row>…</row>` blocks out of the buffer and parse them into `queue`.
  const drain = (final) => {
    let pos = 0;
    while (pos < buffer.length) {
      const start = buffer.indexOf('<row', pos);
      if (start === -1) {
        pos = final ? buffer.length : Math.max(pos, buffer.length - 8);
        break;
      }
      const afterName = buffer[start + 4];
      if (afterName !== '>' && afterName !== ' ' && afterName !== '/' && afterName !== '\t' && afterName !== '\n' && afterName !== '\r') {
        // e.g. <rowBreaks …> — not a row element
        pos = start + 4;
        continue;
      }
      const openEnd = buffer.indexOf('>', start + 4);
      if (openEnd === -1) break;
      const openTag = buffer.slice(start, openEnd + 1);
      if (/\/\s*>$/.test(openTag)) {
        // `<row …/>`: empty row
        queue.push([]);
        pos = openEnd + 1;
        continue;
      }
      const attrs = openTag.slice(4, -1);
      const close = buffer.indexOf('</row>', openEnd + 1);
      if (close === -1) break;
      const inner = buffer.slice(openEnd + 1, close);
      queue.push(parseRowXml(attrs, inner, shared, styles, date1904));
      pos = close + 6;
    }
    buffer = buffer.slice(pos);
  };

  let sawSheet = false;
  const unzip = new Unzip();
  unzip.register(UnzipInflate);
  unzip.onfile = (file) => {
    if (file.name !== sheetPath) {
      file.ondata = () => {};
      file.start();
      return;
    }
    sawSheet = true;
    file.ondata = (err, chunk, final) => {
      if (err) {
        failure = err;
        return;
      }
      if (chunk && chunk.length) buffer += decoder.decode(chunk, { stream: !final });
      if (final) {
        buffer += decoder.decode();
        drain(true);
      } else {
        drain(false);
      }
    };
    file.start();
  };

  const stream = createReadStream(filePath, { highWaterMark: 1 << 15 });
  try {
    for await (const buf of stream) {
      unzip.push(buf, false);
      if (failure) throw failure;
      while (queue.length) yield queue.shift();
    }
  } finally {
    stream.destroy();
  }
  unzip.push(new Uint8Array(0), true);
  if (failure) throw failure;
  drain(true);
  if (!sawSheet) throw xmlError('ERR_XLSX', `${filePath}: worksheet part ${sheetPath} is missing from the archive`);
  while (queue.length) yield queue.shift();
}

function isBlankRow(row) {
  for (const v of row) if (v !== undefined && v !== null && String(v).trim() !== '') return false;
  return true;
}

/**
 * Open one worksheet as a table: the first non-blank row is the header; rows are arrays of strings
 * aligned to the header. Fully blank rows are skipped. Values are kept verbatim (spaces included);
 * header names are trimmed and blank header cells fall back to their column letter.
 *
 * @param {string} filePath .xlsx / .xlsm
 * @param {{ sheet?: number|string }} [options] sheet index (0-based) or sheet name; default 0
 * @returns {Promise<{ sheet: string, sheets: string[], header: string[], rows: AsyncGenerator<string[]> }>}
 */
export async function openXlsxTable(filePath, options = {}) {
  const { sheet = 0 } = options;
  const info = await readWorkbookInfo(filePath);
  const names = info.sheets.map((s) => s.name);
  let chosen;
  if (typeof sheet === 'number') {
    if (!Number.isInteger(sheet) || sheet < 0 || sheet >= info.sheets.length) {
      throw xmlError('ERR_XLSX', `wordfold: sheet index ${sheet} is out of range; ${filePath} has ${names.length} sheet(s): ${names.join(', ')}`);
    }
    chosen = info.sheets[sheet];
  } else {
    chosen = info.sheets.find((s) => s.name === sheet);
    if (!chosen) {
      throw xmlError('ERR_XLSX', `wordfold: sheet "${sheet}" not found in ${filePath}; available: ${names.join(', ')}`);
    }
  }
  const [shared, styles] = await Promise.all([loadSharedStrings(filePath), loadStyles(filePath)]);
  const iterator = streamSheetRows(filePath, chosen.path, { shared, styles, date1904: info.date1904 })[Symbol.asyncIterator]();
  let header = null;
  let width = 0;
  for (;;) {
    const step = await iterator.next();
    if (step.done) break;
    if (isBlankRow(step.value)) continue;
    const raw = step.value;
    width = raw.length;
    header = new Array(width);
    for (let c = 0; c < width; c++) {
      const name = String(raw[c] ?? '').replace(/^\uFEFF/, '').trim();
      header[c] = name || columnName(c);
    }
    break;
  }
  if (!header) header = [];

  async function* rows() {
    for (;;) {
      const step = await iterator.next();
      if (step.done) return;
      if (isBlankRow(step.value)) continue;
      const row = new Array(header.length).fill('');
      const raw = step.value;
      for (let c = 0; c < header.length; c++) row[c] = raw[c] ?? '';
      yield row;
    }
  }
  return { sheet: chosen.name, sheets: names, header, rows: rows() };
}

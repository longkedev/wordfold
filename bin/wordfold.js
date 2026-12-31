#!/usr/bin/env node
import { createReadStream, existsSync, readFileSync } from 'node:fs';
import { basename, extname, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import {
  writeSet,
  importSet,
  verifySet,
  loadManifest,
  mergeSet,
  readBlocks,
  readRows,
  listTables,
  parseCsv,
  renderTemplate,
  renderEach,
  openXlsxTable,
  detectFormat,
} from '../src/index.js';

function parseArgs(argv) {
  const positional = [];
  const flags = {};
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg.startsWith('--')) {
      const next = argv[i + 1];
      if (next === undefined || next.startsWith('--')) flags[arg] = true;
      else {
        flags[arg] = next;
        i++;
      }
    } else {
      positional.push(arg);
    }
  }
  return { positional, flags };
}

function fail(message) {
  console.error(`error: ${message}`);
  process.exit(1);
}

async function csvInput(path, delimiter, hasHeader) {
  const parser = parseCsv(createReadStream(path), { delimiter });
  const first = await parser.next();
  let header = null;
  if (hasHeader) header = first.value ?? null;
  async function* rows() {
    if (!hasHeader && !first.done && first.value) yield first.value;
    for await (const row of parser) yield row;
  }
  return { header, rows: rows() };
}

async function jsonlInput(path) {
  const rl = createInterface({ input: createReadStream(path), crlfDelay: Infinity });
  const iterator = rl[Symbol.asyncIterator]();
  const first = await iterator.next();
  let header = null;
  let pending = null;
  if (!first.done && first.value.trim() !== '') {
    const value = JSON.parse(first.value);
    if (value && typeof value === 'object' && !Array.isArray(value)) {
      header = Object.keys(value);
      pending = header.map((k) => value[k]);
    } else if (Array.isArray(value)) {
      pending = value;
    } else {
      fail('jsonl rows must be arrays or objects');
    }
  }
  async function* rows() {
    if (pending) yield pending;
    for (;;) {
      const step = await iterator.next();
      if (step.done) break;
      const line = step.value.trim();
      if (!line) continue;
      const value = JSON.parse(line);
      if (Array.isArray(value)) yield value;
      else if (value && typeof value === 'object') yield header.map((k) => value[k]);
      else fail('jsonl rows must be arrays or objects');
    }
  }
  return { header, rows: rows() };
}

async function cmdSplit(args) {
  const input = args[0];
  if (!input) fail('usage: wordfold split <input.csv|input.jsonl> [--out dir] [--rows-per-file N] [--title T]');
  if (!existsSync(input)) fail(`input not found: ${input}`);
  const ext = extname(input).toLowerCase();
  const format = args['--format'] || (ext === '.jsonl' || ext === '.ndjson' || ext === '.json' ? 'jsonl' : 'csv');
  const hasHeader = format === 'csv' ? !args['--no-header'] : false;

  let source;
  if (format === 'csv') {
    const delimiter = args['--delimiter'] || (ext === '.tsv' ? '\t' : ',');
    source = await csvInput(input, delimiter, hasHeader);
  } else {
    source = await jsonlInput(input);
  }

  const outDir = resolve(args['--out'] || `${basename(input, extname(input))}-wordfold`);
  const t0 = Date.now();
  const manifest = await writeSet(source.rows, {
    outDir,
    rowsPerFile: Number(args['--rows-per-file'] || 50_000),
    header: source.header,
    columns: args['--columns'] ? Number(args['--columns']) : undefined,
    title: args['--title'] || null,
    partHeading: args['--part-heading'] || null,
    prefix: args['--prefix'] || 'part-',
    level: Number(args['--level'] || 1),
  });
  const seconds = ((Date.now() - t0) / 1000).toFixed(2);
  const bytes = manifest.parts.reduce((n, p) => n + p.bytes, 0);
  console.log(`rows      : ${manifest.totalRows}`);
  console.log(`parts     : ${manifest.parts.length}`);
  console.log(`bytes     : ${bytes}`);
  console.log(`elapsed   : ${seconds}s`);
  console.log(`manifest  : ${resolve(outDir, 'manifest.json')}`);
}

function jsonlRecordsInput(path) {
  async function* records() {
    const rl = createInterface({ input: createReadStream(path), crlfDelay: Infinity });
    for await (const line of rl) {
      const trimmed = line.trim();
      if (!trimmed) continue;
      const value = JSON.parse(trimmed);
      if (value && typeof value === 'object') yield value;
      else fail('jsonl records must be objects or arrays');
    }
  }
  return records();
}

function loadVars(args) {
  const hasVars = args['--vars'] !== undefined || args['--vars-file'] !== undefined;
  if (!hasVars) return null;
  let vars;
  try {
    const text = args['--vars-file'] !== undefined ? readFileSync(resolve(String(args['--vars-file'])), 'utf8') : String(args['--vars'] === true ? '' : args['--vars']);
    vars = JSON.parse(text);
  } catch (err) {
    fail(`cannot parse vars as JSON: ${err.message}`);
  }
  if (!vars || typeof vars !== 'object' || Array.isArray(vars)) fail('vars must be a JSON object');
  return vars;
}

function dataFormat(path, explicit) {
  if (explicit) return explicit;
  const ext = extname(path).toLowerCase();
  if (ext === '.jsonl' || ext === '.ndjson' || ext === '.json') return 'jsonl';
  const fmt = detectFormat(path);
  if (fmt === 'xlsx' || fmt === 'xlsm') return 'xlsx';
  if (fmt === 'xls' || fmt === 'xlsb' || fmt === 'ods') {
    fail(`${path} is ${fmt.toUpperCase()}, not .xlsx. Save it as .xlsx in Excel/WPS, or convert: \`soffice --headless --convert-to xlsx --outdir out ${path}\``);
  }
  return 'csv';
}

async function tabularInput(path, args) {
  const format = dataFormat(path, args['--format']);
  if (format === 'xlsx') {
    const sheetArg = args['--sheet'];
    if (sheetArg === true) fail('--sheet needs a sheet number or name');
    const sheet = sheetArg === undefined ? 0 : /^\d+$/.test(String(sheetArg)) ? Number(sheetArg) : String(sheetArg);
    const table = await openXlsxTable(path, { sheet });
    if (!table.header.length) fail(`sheet "${table.sheet}" has no rows; the first row must be a header`);
    return { format, header: table.header, rows: table.rows, sheet: table.sheet };
  }
  if (format === 'jsonl') {
    return { format, header: null, rows: jsonlRecordsInput(path), sheet: null };
  }
  if (format !== 'csv') fail('--format must be csv, jsonl or xlsx');
  const ext = extname(path).toLowerCase();
  const delimiter = args['--delimiter'] || (ext === '.tsv' ? '\t' : ',');
  const source = await csvInput(path, delimiter, true);
  if (!source.header) fail('csv input needs a header row (placeholders match column names)');
  return { format, header: source.header, rows: source.rows, sheet: null };
}

async function cmdRenderEach(args) {
  const template = args[0];
  const input = args[1];
  const outDir = args['--out-dir'];
  if (!template || !input || !outDir || outDir === true) {
    fail('usage: wordfold render-each <template.docx> <data.xlsx|data.csv|data.jsonl> --out-dir <dir> [--name "证书-\${name}.docx"] [--sheet NAME|N] [--vars JSON | --vars-file file] [--strict] [--skip-errors] [--no-overwrite] [--no-manifest] [--delimiter ,]');
  }
  if (!existsSync(template)) fail(`template not found: ${template}`);
  if (!existsSync(input)) fail(`input not found: ${input}`);
  if (args['--name'] === true) fail('--name needs a pattern, e.g. --name "证书-\${name}.docx"');
  const vars = loadVars(args);
  const source = await tabularInput(input, args);
  const options = {
    outDir: resolve(outDir),
    name: args['--name'],
    columns: source.format === 'jsonl' ? undefined : source.header,
    vars,
    strict: args['--strict'] === true,
    skipErrors: args['--skip-errors'] === true,
    overwrite: args['--no-overwrite'] !== true,
    manifest: args['--no-manifest'] !== true,
    level: Number(args['--level'] || 1),
  };
  const t0 = Date.now();
  const result = await renderEach(template, source.rows, options);
  const seconds = ((Date.now() - t0) / 1000).toFixed(2);
  console.log(`documents : ${result.count}`);
  console.log(`fields    : ${result.fields.join(', ')}`);
  console.log(`out dir   : ${result.outDir}`);
  if (result.manifest) console.log(`manifest  : ${result.manifest}`);
  for (const failure of result.errors.slice(0, 20)) console.error(`FAIL record ${failure.index}: ${failure.error.message}`);
  if (result.errors.length > 20) console.error(`... and ${result.errors.length - 20} more`);
  if (result.errors.length) console.log(`failed    : ${result.errors.length}`);
  console.log(`elapsed   : ${seconds}s`);
  if (result.errors.length) process.exitCode = 1;
}

async function cmdRender(args) {
  const template = args[0];
  const input = args[1];
  const out = args['--out'];
  const hasVars = args['--vars'] !== undefined || args['--vars-file'] !== undefined;
  if (!template || !out || out === true || (!input && !hasVars)) {
    fail('usage: wordfold render <template.docx> [data.xlsx|data.csv|data.jsonl] --out <file.docx> [--row N] [--vars JSON | --vars-file file] [--table N] [--sheet NAME|N] [--strict] [--delimiter ,]');
  }
  if (!existsSync(template)) fail(`template not found: ${template}`);
  if (input && !existsSync(input)) fail(`input not found: ${input}`);
  const vars = loadVars(args);
  const table = args['--table'] !== undefined ? Number(args['--table']) : undefined;
  if (table !== undefined && (!Number.isInteger(table) || table < 0)) fail('--table must be a non-negative integer');
  const row = args['--row'] !== undefined ? Number(args['--row']) : undefined;
  if (row !== undefined && (!Number.isInteger(row) || row < 0)) fail('--row must be a non-negative integer');
  const options = {
    out: resolve(out),
    table,
    row,
    vars,
    strict: args['--strict'] === true,
    level: Number(args['--level'] || 1),
  };

  const t0 = Date.now();
  let result;
  if (!input) {
    result = await renderTemplate(template, [], options);
  } else {
    const source = await tabularInput(input, args);
    result = await renderTemplate(template, source.rows, source.header ? { ...options, columns: source.header } : options);
  }
  const seconds = ((Date.now() - t0) / 1000).toFixed(2);
  console.log(`rows      : ${result.rows}`);
  console.log(`table     : ${result.table}`);
  console.log(`fields    : ${result.placeholders.join(', ')}`);
  if (result.vars.length) console.log(`vars      : ${result.vars.join(', ')}`);
  console.log(`parts     : ${result.parts.join(', ')}`);
  console.log(`bytes     : ${result.bytes}`);
  console.log(`elapsed   : ${seconds}s`);
  console.log(`file      : ${result.file}`);
}

async function cmdRead(args) {
  const input = args[0];
  if (!input) fail('usage: wordfold read <file.docx> [--table N] [--limit N] [--text]');
  const limit = Number(args['--limit'] || Infinity);
  const tableArg = args['--table'];
  let count = 0;

  if (tableArg !== undefined) {
    const table = /^\d+$/.test(String(tableArg)) ? Number(tableArg) : tableArg;
    for await (const row of readRows(input, { table })) {
      count++;
      if (count <= limit) {
        if (args['--text']) console.log(row.values.map((v) => String(v).replace(/\n/g, ' ')).join('\t'));
        else console.log(JSON.stringify(row.values));
      }
    }
    console.error(`rows: ${count}${Number.isFinite(limit) && count > limit ? ' (limited)' : ''}`);
    return;
  }

  for await (const block of readBlocks(input, { includeEmpty: args['--empty'] === true })) {
    count++;
    if (count > limit) continue;
    if (args['--text']) {
      if (block.type === 'paragraph' || block.type === 'heading') {
        const prefix = block.type === 'heading' ? `${'#'.repeat(block.level)} ` : '';
        console.log(prefix + block.text.replace(/\n/g, ' '));
      } else if (block.type === 'row') {
        console.log(block.values.map((v) => v.replace(/\n/g, ' ')).join('\t'));
      }
    } else if (args['--table'] === undefined && args['--rows-only'] && block.type !== 'row') {
      continue;
    } else {
      console.log(JSON.stringify(block));
    }
  }
  console.error(`blocks: ${count}${Number.isFinite(limit) && count > limit ? ' (limited)' : ''}`);
}

async function cmdTables(args) {
  const input = args[0];
  if (!input) fail('usage: wordfold tables <file.docx>');
  for (const table of await listTables(input)) {
    console.log(`${table.index}\t${table.rows}\t${table.columns}`);
  }
}

async function cmdMerge(args) {
  const input = args[0];
  const out = args[1] || args['--out'];
  if (!input || !out) fail('usage: wordfold merge <manifest.json> <out.docx>');
  const t0 = Date.now();
  const result = await mergeSet(input, resolve(out), {
    pageBreak: args['--no-page-break'] !== true,
    verify: args['--no-verify'] !== true,
  });
  const seconds = ((Date.now() - t0) / 1000).toFixed(2);
  console.log(`file      : ${result.file}`);
  console.log(`parts     : ${result.parts}`);
  console.log(`rows      : ${result.rows}`);
  console.log(`bytes     : ${result.bytes}`);
  console.log(`elapsed   : ${seconds}s`);
}

async function cmdVerify(args) {
  const input = args[0];
  if (!input) fail('usage: wordfold verify <manifest.json>');
  const manifest = loadManifest(input);
  const problems = await verifySet(input, { checkRows: args['--no-rows'] !== true });
  if (problems.length) {
    for (const problem of problems) console.log(`FAIL ${problem}`);
    process.exit(1);
  }
  let rows = 0;
  for await (const row of importSet(input)) {
    if (row.index !== rows) fail(`row index gap at ${rows}`);
    rows++;
  }
  if (rows !== manifest.totalRows) fail(`read ${rows} rows, manifest says ${manifest.totalRows}`);
  console.log(`OK: ${manifest.parts.length} parts, ${rows} rows, hashes, row counts and indexes consistent`);
}

const { positional, flags } = parseArgs(process.argv.slice(2));
const [command, ...rest] = positional;

switch (command) {
  case 'split':
    await cmdSplit({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  case 'render':
    await cmdRender({ ...flags, 0: rest[0], 1: rest[1] }).catch((err) => fail(err.message));
    break;
  case 'render-each':
    await cmdRenderEach({ ...flags, 0: rest[0], 1: rest[1] }).catch((err) => fail(err.message));
    break;
  case 'read':
    await cmdRead({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  case 'tables':
    await cmdTables({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  case 'merge':
    await cmdMerge({ ...flags, 0: rest[0], 1: rest[1] }).catch((err) => fail(err.message));
    break;
  case 'verify':
    await cmdVerify({ ...flags, 0: rest[0] }).catch((err) => fail(err.message));
    break;
  default:
    console.log(`wordfold — bounded-memory docx read/write/split/merge

usage:
  wordfold split <input.csv|input.jsonl> [--out dir] [--rows-per-file N] [--title T] [--part-heading "Part {n}"] [--no-header]
  wordfold render <template.docx> [data.xlsx|data.csv|data.jsonl] --out <file.docx> [--row N] [--vars JSON | --vars-file file] [--table N] [--sheet NAME|N] [--strict] [--delimiter ,]
  wordfold render-each <template.docx> <data.xlsx|data.csv|data.jsonl> --out-dir dir [--name "证书-\${name}.docx"] [--sheet NAME|N] [--vars JSON | --vars-file file] [--strict] [--skip-errors] [--no-overwrite] [--no-manifest]
  wordfold read <file.docx> [--table N] [--limit N] [--text]
  wordfold tables <file.docx>
  wordfold merge <manifest.json> <out.docx> [--no-page-break]
  wordfold verify <manifest.json> [--no-rows]
`);
}

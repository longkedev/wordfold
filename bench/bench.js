// Benchmark: write N rows as a split docx set, verify it, read it back and merge it.
//
//   node bench/bench.js [rows=1000000] [rowsPerFile=50000] [--keep]
//
// Peak RSS is the process maxrss (what /usr/bin/time -l reports on macOS); heapUsed is the
// live V8 heap right after the phase finishes, before garbage collection.

import { mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { writeSet, verifySet, importSet, mergeSet, readRows, listTables } from '../src/index.js';

const args = process.argv.slice(2);
const keep = args.includes('--keep');
const positional = args.filter((a) => !a.startsWith('--'));
const totalRows = Number(positional[0] || 1_000_000);
const rowsPerFile = Number(positional[1] || 50_000);

const CITIES = ['北京', '上海', '广州', '深圳', '杭州', '成都', '武汉', '西安'];
const HEADER = ['id', 'user', 'city', 'email', 'amount', 'note'];
const rowAt = (i) => [i, `user-${i % 50000}`, CITIES[i % 8], `customer_${i}@example.com`, i % 100000, `note ${i % 1000}`];

const mb = (n) => `${(n / 1048576).toFixed(1)} MB`;
const secs = (ms) => `${(ms / 1000).toFixed(2)}s`;
const mem = () => {
  const m = process.memoryUsage();
  return `rss ${mb(m.rss)}, heapUsed ${mb(m.heapUsed)}`;
};

const outDir = keep ? join(import.meta.dirname, 'tmp', `bench-${totalRows}`) : mkdtempSync(join(tmpdir(), 'wordfold-bench-'));
mkdirSync(outDir, { recursive: true });

console.log(`rows: ${totalRows}, rowsPerFile: ${rowsPerFile}, out: ${outDir}`);

async function* source() {
  for (let i = 0; i < totalRows; i++) yield rowAt(i);
}

let t0 = performance.now();
const manifest = await writeSet(source(), { outDir, rowsPerFile, header: HEADER });
console.log(`writeSet   : ${secs(performance.now() - t0)} | ${manifest.parts.length} parts, ${mb(manifest.parts.reduce((n, p) => n + p.bytes, 0))} | ${mem()}`);

t0 = performance.now();
const problems = await verifySet(join(outDir, 'manifest.json'), { checkRows: !args.includes('--fast') });
console.log(`verifySet  : ${secs(performance.now() - t0)} | ${problems.length ? problems.join('; ') : 'ok (sha256, sizes, rows, indexes)'} | ${mem()}`);

t0 = performance.now();
let count = 0;
let bad = 0;
for await (const row of importSet(join(outDir, 'manifest.json'))) {
  const expected = rowAt(row.index).map(String);
  if (row.values.length !== expected.length || row.values.some((v, k) => v !== expected[k])) bad++;
  count++;
}
console.log(`importSet  : ${secs(performance.now() - t0)} | ${count} rows, ${bad} mismatches | ${mem()}`);

t0 = performance.now();
const mergedFile = join(outDir, 'merged.docx');
const merged = await mergeSet(join(outDir, 'manifest.json'), mergedFile);
console.log(`mergeSet   : ${secs(performance.now() - t0)} | ${merged.parts} parts -> ${mb(merged.bytes)} | ${mem()}`);

t0 = performance.now();
const tables = await listTables(mergedFile);
let firstTableRows = 0;
for await (const row of readRows(mergedFile, { table: 0 })) firstTableRows += row.values.length;
console.log(`read merged: ${secs(performance.now() - t0)} | ${tables.length} tables, first table ${tables[0].rows} rows (${firstTableRows} cells) | ${mem()}`);

if (!keep) rmSync(outDir, { recursive: true, force: true });
else console.log(`kept: ${outDir}`);

// Benchmark: render a Word template by repeating one placeholder row per record.
//
//   node bench/render.js [rows=100000] [--keep]
//
// Peak RSS is the process maxrss (what /usr/bin/time -l reports on macOS); heapUsed is the
// live V8 heap right after each phase, before garbage collection.

import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { writeTableDoc, renderTemplate, readRows } from '../src/index.js';

const args = process.argv.slice(2);
const keep = args.includes('--keep');
const totalRows = Number(args.find((a) => !a.startsWith('--')) || 100_000);

const CITIES = ['北京', '上海', '广州', '深圳', '杭州', '成都', '武汉', '西安'];
const HEADER = ['id', 'user', 'city', 'email', 'amount', 'note'];
const rowAt = (i) => [i, `user-${i % 50000}`, CITIES[i % 8], `customer_${i}@example.com`, i % 100000, `note ${i % 1000}`];

const mb = (n) => `${(n / 1048576).toFixed(1)} MB`;
const secs = (ms) => `${(ms / 1000).toFixed(2)}s`;
const mem = () => {
  const m = process.memoryUsage();
  return `rss ${mb(m.rss)}, heapUsed ${mb(m.heapUsed)}`;
};

const outDir = keep ? join(import.meta.dirname, 'tmp', `render-${totalRows}`) : mkdtempSync(join(tmpdir(), 'wordfold-render-bench-'));
const template = join(outDir, 'template.docx');
const output = join(outDir, 'output.docx');

console.log(`rows: ${totalRows}, out: ${outDir}`);

await writeTableDoc([HEADER.map((h) => `\${${h}}`)], { out: template, header: HEADER, title: 'Invoice' });

async function* records() {
  for (let i = 0; i < totalRows; i++) {
    const values = rowAt(i);
    yield Object.fromEntries(HEADER.map((h, k) => [h, values[k]]));
  }
}

let t0 = performance.now();
const result = await renderTemplate(template, records(), { out: output });
console.log(`renderTemplate: ${secs(performance.now() - t0)} | ${result.rows} rows, ${mb(result.bytes)} | ${mem()}`);

t0 = performance.now();
let count = 0;
let bad = 0;
for await (const row of readRows(output)) {
  if (row.rowNumber === 1) continue; // header
  const expected = rowAt(count).map(String);
  if (row.values.length !== expected.length || row.values.some((v, k) => v !== expected[k])) bad++;
  count++;
}
console.log(`verify rows   : ${secs(performance.now() - t0)} | ${count} rows, ${bad} mismatches | ${mem()}`);

if (!keep) rmSync(outDir, { recursive: true, force: true });
else console.log(`kept: ${outDir}`);

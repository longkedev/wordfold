// Benchmark: render one complete .docx per record (certificates, letters, mail merge).
//
//   node bench/batch.js [records=1000] [--keep]
//
// Peak RSS is the process maxrss (what /usr/bin/time -l reports on macOS); heapUsed is the
// live V8 heap right after each phase, before garbage collection.

import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { writeDocx, renderEach, readParagraphs } from '../src/index.js';

const args = process.argv.slice(2);
const keep = args.includes('--keep');
const total = Number(args.find((a) => !a.startsWith('--')) || 1000);

const AWARDS = ['一等奖', '二等奖', '三等奖', '优秀奖'];
const mb = (n) => `${(n / 1048576).toFixed(1)} MB`;
const secs = (ms) => `${(ms / 1000).toFixed(2)}s`;
const mem = () => {
  const m = process.memoryUsage();
  return `rss ${mb(m.rss)}, heapUsed ${mb(m.heapUsed)}`;
};
const recordAt = (i) => ({
  cert_no: `A2026-${String(i + 1).padStart(4, '0')}`,
  name: `获奖者 ${i + 1}`,
  award: AWARDS[i % AWARDS.length],
  teacher: `老师 ${i % 17}`,
  date: '2026-12-20',
  issuer: '某某教育基金会',
});

const outDir = keep ? join(import.meta.dirname, 'tmp', `batch-${total}`) : mkdtempSync(join(tmpdir(), 'wordfold-batch-bench-'));
const template = join(outDir, 'template.docx');
const docsDir = join(outDir, 'documents');
console.log(`records: ${total}, out: ${outDir}`);

await writeDocx(
  (async function* () {
    yield { type: 'heading', level: 1, text: 'Certificate of achievement' };
    yield { type: 'paragraph', text: 'This certifies that ${name} (${cert_no}) took part in the 2026 programme.' };
    yield { type: 'paragraph', text: 'Award: ${award}   Date: ${date}', bold: true };
    yield { type: 'table', header: ['Field', 'Value'], rows: [['Teacher', '${teacher}'], ['Issuer', '${issuer}']] };
    yield { type: 'paragraph', text: 'Verify: https://example.org/cert/${cert_no}' };
  })(),
  { out: template },
);

async function* records() {
  for (let i = 0; i < total; i++) yield recordAt(i);
}

let t0 = performance.now();
const result = await renderEach(template, records(), { outDir: docsDir, name: 'certificate-${cert_no}.docx' });
const totalBytes = result.files.reduce((n, f) => n + f.bytes, 0);
console.log(
  `renderEach   : ${secs(performance.now() - t0)} | ${result.count} documents, ${mb(totalBytes)} total, ` +
    `${Math.round(totalBytes / Math.max(1, result.count) / 1024)} KB avg | ${mem()}`,
);

// Read every document back and check that its own record is in there and no placeholder survived.
t0 = performance.now();
let bad = 0;
for (const file of result.files) {
  const i = file.index - 1;
  const rec = recordAt(i);
  let text = '';
  for await (const p of readParagraphs(file.file)) text += `${p.text}\n`;
  if (!text.includes(rec.name) || !text.includes(rec.award) || !text.includes(rec.cert_no) || text.includes('${')) bad++;
}
console.log(`verify docs  : ${secs(performance.now() - t0)} | ${result.count} documents, ${bad} mismatches | ${mem()}`);
console.log(`peak rss     : ${mb(process.resourceUsage().maxRSS * 1024)}`);

if (!keep) rmSync(outDir, { recursive: true, force: true });
else console.log(`kept: ${outDir}`);

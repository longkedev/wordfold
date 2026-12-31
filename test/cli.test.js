import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readRows } from '../src/index.js';

const BIN = new URL('../bin/wordfold.js', import.meta.url).pathname;

function run(args) {
  const res = spawnSync(process.execPath, [BIN, ...args], { encoding: 'utf8' });
  return { code: res.status, stdout: res.stdout, stderr: res.stderr };
}

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-cli-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

test('cli: split csv -> verify -> read -> tables -> merge', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const csv = join(dir, 'data.csv');
    const lines = ['id,name,note'];
    for (let i = 0; i < 250; i++) lines.push(`${i},"user,${i}","note ""${i}"""`);
    writeFileSync(csv, lines.join('\n') + '\n');

    const outDir = join(dir, 'out');
    const split = run(['split', csv, '--out', outDir, '--rows-per-file', '100', '--title', 'CLI 测试']);
    assert.equal(split.code, 0, split.stderr);
    assert.match(split.stdout, /parts\s+: 3/);
    assert.match(split.stdout, /rows\s+: 250/);

    const manifest = JSON.parse(readFileSync(join(outDir, 'manifest.json'), 'utf8'));
    assert.equal(manifest.totalRows, 250);
    assert.deepEqual(manifest.parts.map((p) => p.rows), [100, 100, 50]);

    const verify = run(['verify', join(outDir, 'manifest.json')]);
    assert.equal(verify.code, 0, verify.stderr);
    assert.match(verify.stdout, /OK: 3 parts, 250 rows/);

    const tables = run(['tables', join(outDir, 'part-0001.docx')]);
    assert.equal(tables.code, 0, tables.stderr);
    assert.equal(tables.stdout.trim(), '0\t101\t3');

    const readRowsOut = run(['read', join(outDir, 'part-0002.docx'), '--table', '0', '--limit', '2']);
    assert.equal(readRowsOut.code, 0, readRowsOut.stderr);
    assert.deepEqual(JSON.parse(readRowsOut.stdout.trim().split('\n')[0]), ['id', 'name', 'note']);
    assert.deepEqual(JSON.parse(readRowsOut.stdout.trim().split('\n')[1]), ['100', 'user,100', 'note "100"']);
    assert.match(readRowsOut.stderr, /rows: 101/);

    const readText = run(['read', join(outDir, 'part-0001.docx'), '--text', '--limit', '3']);
    assert.equal(readText.code, 0, readText.stderr);
    assert.match(readText.stdout, /# CLI 测试/);
    assert.match(readText.stdout, /id\tname\tnote/);

    const readBlocksOut = run(['read', join(outDir, 'part-0001.docx'), '--limit', '2']);
    const events = readBlocksOut.stdout.trim().split('\n').map((l) => JSON.parse(l));
    assert.deepEqual(events[0], { type: 'heading', level: 1, text: 'CLI 测试', style: 'Heading1' });
    assert.equal(events[1].type, 'tableStart');

    const merged = join(dir, 'merged.docx');
    const merge = run(['merge', join(outDir, 'manifest.json'), merged]);
    assert.equal(merge.code, 0, merge.stderr);
    assert.match(merge.stdout, /parts\s+: 3/);
    assert.match(merge.stdout, /rows\s+: 250/);
    assert.equal(readFileSync(merged).length > 0, true);

    let total = 0;
    for await (const row of readRows(merged, { table: 'all' })) if (row.rowNumber !== 1) total++;
    assert.equal(total, 250);
  } finally {
    cleanup();
  }
});

test('cli: jsonl split with object rows, no header, and error exits', () => {
  const { dir, cleanup } = tempDir();
  try {
    const jsonl = join(dir, 'data.jsonl');
    const lines = [];
    for (let i = 0; i < 30; i++) lines.push(JSON.stringify({ id: i, name: `u${i}` }));
    writeFileSync(jsonl, lines.join('\n') + '\n');
    const outDir = join(dir, 'jsonl-out');
    const split = run(['split', jsonl, '--out', outDir, '--rows-per-file', '20']);
    assert.equal(split.code, 0, split.stderr);
    const manifest = JSON.parse(readFileSync(join(outDir, 'manifest.json'), 'utf8'));
    assert.equal(manifest.totalRows, 30);
    assert.equal(manifest.hasHeader, true);
    assert.deepEqual(manifest.parts.map((p) => p.rows), [20, 10]);

    const missing = run(['read', join(dir, 'nope.docx')]);
    assert.notEqual(missing.code, 0);
    assert.match(missing.stderr, /^error: /);

    const notWord = join(dir, 'plain.docx');
    writeFileSync(notWord, 'plain text, not a docx');
    const bad = run(['read', notWord]);
    assert.notEqual(bad.code, 0);
    assert.match(bad.stderr, /not a zip-based \.docx/);

    const noArgs = run([]);
    assert.equal(noArgs.code, 0);
    assert.match(noArgs.stdout, /wordfold — bounded-memory docx/);

    // tampering makes verify fail with a non-zero exit code
    const part = join(outDir, 'part-0001.docx');
    writeFileSync(part, readFileSync(part).subarray(0, 100));
    const failed = run(['verify', join(outDir, 'manifest.json')]);
    assert.equal(failed.code, 1);
    assert.match(failed.stdout, /FAIL/);
  } finally {
    cleanup();
  }
});

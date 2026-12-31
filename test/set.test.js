import test from 'node:test';
import assert from 'node:assert/strict';
import { appendFileSync, existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  writeSet,
  importSet,
  verifySet,
  locateRow,
  loadManifest,
  mergeSet,
  readBlocks,
  readRows,
  listTables,
} from '../src/index.js';

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-set-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

async function collect(iterable) {
  const out = [];
  for await (const item of iterable) out.push(item);
  return out;
}

async function* rowSource(count, { failAt = -1 } = {}) {
  for (let i = 0; i < count; i++) {
    if (i === failAt) throw new Error('source failed');
    yield [i, `user-${i}`, i % 2 ? '广州' : '杭州', `n-${i}`];
  }
}

test('writeSet: rows are split into parts with a manifest and importSet restores order', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const manifest = await writeSet(rowSource(1050), {
      outDir: dir,
      rowsPerFile: 400,
      header: ['id', 'user', 'city', 'note'],
      partHeading: '第 {n} 部分',
    });
    assert.equal(manifest.format, 'wordfold/1');
    assert.equal(manifest.totalRows, 1050);
    assert.equal(manifest.hasHeader, true);
    assert.deepEqual(manifest.parts.map((p) => [p.file, p.rows, p.startIndex, p.firstDataRow]), [
      ['part-0001.docx', 400, 0, 2],
      ['part-0002.docx', 400, 400, 2],
      ['part-0003.docx', 250, 800, 2],
    ]);
    for (const part of manifest.parts) {
      assert.equal(statSync(join(dir, part.file)).size, part.bytes);
      assert.match(part.sha256, /^[0-9a-f]{64}$/);
    }
    assert.equal(JSON.parse(readFileSync(join(dir, 'manifest.json'), 'utf8')).totalRows, 1050);

    // each part is a real docx with its heading, header row and data
    const firstBlocks = await collect(readBlocks(join(dir, 'part-0001.docx')));
    assert.deepEqual(firstBlocks[0], { type: 'heading', level: 1, text: '第 1 部分', style: 'Heading1' });
    assert.deepEqual(firstBlocks[1], { type: 'tableStart', tableIndex: 0, columns: 4 });
    assert.deepEqual(firstBlocks[2].values, ['id', 'user', 'city', 'note']);

    const rows = await collect(importSet(join(dir, 'manifest.json')));
    assert.equal(rows.length, 1050);
    rows.forEach((row, i) => {
      assert.equal(row.index, i);
      assert.equal(row.rowNumber, (i % 400) + 2);
      assert.deepEqual(row.values, [String(i), `user-${i}`, i % 2 ? '广州' : '杭州', `n-${i}`]);
    });
    assert.equal(rows[400].part, 'part-0002.docx');
    assert.equal(rows[800].fileIndex, 3);

    // skipHeader: false keeps the header row as part of the stream
    const withHeader = await collect(importSet(join(dir, 'manifest.json'), { skipHeader: false }));
    assert.equal(withHeader.length, 1053);
    assert.deepEqual(withHeader[0].values, ['id', 'user', 'city', 'note']);

    // verifying hashes while reading
    const verified = await collect(importSet(join(dir, 'manifest.json'), { verify: true }));
    assert.equal(verified.length, 1050);
  } finally {
    cleanup();
  }
});

test('writeSet: zero rows', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const a = join(dir, 'a');
    const m1 = await writeSet([], { outDir: a, header: ['id', 'name'] });
    assert.equal(m1.totalRows, 0);
    assert.equal(m1.parts.length, 1);
    assert.equal(m1.parts[0].rows, 0);
    assert.deepEqual(await collect(importSet(join(a, 'manifest.json'))), []);
    assert.deepEqual(await listTables(join(a, 'part-0001.docx')), [{ index: 0, rows: 1, columns: 2 }]);
    assert.deepEqual(await verifySet(join(a, 'manifest.json')), []);

    const b = join(dir, 'b');
    const m2 = await writeSet([], { outDir: b });
    assert.equal(m2.parts.length, 0);
    assert.deepEqual(await collect(importSet(join(b, 'manifest.json'))), []);
    assert.deepEqual(await verifySet(join(b, 'manifest.json')), []);
  } finally {
    cleanup();
  }
});

test('writeSet: a failing row source removes every part and writes no manifest', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const out = join(dir, 'out');
    await assert.rejects(
      () => writeSet(rowSource(1000, { failAt: 450 }), { outDir: out, rowsPerFile: 400, header: ['id', 'user', 'city', 'note'] }),
      /source failed/,
    );
    assert.deepEqual(readdirSync(out), []);
  } finally {
    cleanup();
  }
});

test('locateRow: maps a global index back to part, file index and in-table row number', async () => {
  const { dir, cleanup } = tempDir();
  try {
    await writeSet(rowSource(1050), { outDir: dir, rowsPerFile: 400, header: ['id', 'user', 'city', 'note'] });
    const manifestPath = join(dir, 'manifest.json');
    for (const index of [0, 1, 399, 400, 799, 800, 1049]) {
      const loc = locateRow(manifestPath, index);
      assert.ok(loc, `index ${index} must resolve`);
      const rows = await collect(readRows(join(dir, loc.part)));
      assert.equal(rows[loc.rowNumber - 1].values[0], String(index));
      assert.equal(rows[loc.rowNumber - 1].rowNumber, loc.rowNumber);
      assert.equal(loc.tableIndex, 0);
    }
    assert.equal(locateRow(manifestPath, 1050), null);
    assert.equal(locateRow(manifestPath, -1), null);
    const manifest = loadManifest(manifestPath);
    assert.deepEqual(locateRow(manifest, 400), { part: 'part-0002.docx', fileIndex: 2, tableIndex: 0, rowNumber: 2 });
  } finally {
    cleanup();
  }
});

test('verifySet: detects missing files, tampering, wrong sizes, row mismatches and index gaps', async () => {
  const { dir, cleanup } = tempDir();
  try {
    await writeSet(rowSource(1000), { outDir: dir, rowsPerFile: 400, header: ['id', 'user', 'city', 'note'] });
    const manifestPath = join(dir, 'manifest.json');
    assert.deepEqual(await verifySet(manifestPath), []);

    // tampered bytes: append garbage to a part
    const part2 = join(dir, 'part-0002.docx');
    const original = readFileSync(part2);
    appendFileSync(part2, Buffer.from('tampered'));
    const tampered = await verifySet(manifestPath, { checkRows: false });
    assert.ok(tampered.some((p) => p.includes('part-0002.docx: size')));
    assert.ok(tampered.some((p) => p.includes('part-0002.docx: sha256 mismatch')));
    assert.deepEqual(tampered.filter((p) => p.includes('part-0001') || p.includes('part-0003')), []);

    // importing with verify: true refuses the tampered part
    await assert.rejects(async () => {
      for await (const _row of importSet(manifestPath, { verify: true })) {
        /* consume */
      }
    }, /part-0002\.docx failed sha256 verification/);
    writeFileSync(part2, original);
    assert.deepEqual(await verifySet(manifestPath), []);

    // manifest says more rows than the docx actually holds
    const manifest = loadManifest(manifestPath);
    manifest.parts[0].rows = 399;
    manifest.totalRows = 998;
    const rowProblems = await verifySet(manifest, { baseDir: dir });
    assert.ok(rowProblems.some((p) => p.includes('part-0001.docx: rows 400 != 399')));
    assert.ok(rowProblems.some((p) => p.includes('startIndex 400 != 399')));
    assert.ok(rowProblems.some((p) => p.includes('totalRows 999 != 998')));

    // missing part
    rmSync(join(dir, 'part-0003.docx'));
    const missing = await verifySet(manifestPath, { checkRows: false });
    assert.ok(missing.some((p) => p.includes('part-0003.docx: missing')));
  } finally {
    cleanup();
  }
});

test('mergeSet: parts are concatenated in order into one docx with page breaks', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const setDir = join(dir, 'set');
    const manifest = await writeSet(rowSource(1050), {
      outDir: setDir,
      rowsPerFile: 400,
      header: ['id', 'user', 'city', 'note'],
      partHeading: '第 {n} 部分',
    });
    const merged = join(dir, 'merged.docx');
    const result = await mergeSet(join(setDir, 'manifest.json'), merged);
    assert.equal(result.parts, 3);
    assert.equal(result.rows, 1050);
    assert.equal(result.bytes, statSync(merged).size);

    const events = await collect(readBlocks(merged));
    const headings = events.filter((e) => e.type === 'heading');
    assert.deepEqual(headings.map((h) => h.text), ['第 1 部分', '第 2 部分', '第 3 部分']);
    assert.equal(events.filter((e) => e.type === 'pagebreak').length, 2);
    assert.deepEqual(await listTables(merged), [
      { index: 0, rows: 401, columns: 4 },
      { index: 1, rows: 401, columns: 4 },
      { index: 2, rows: 251, columns: 4 },
    ]);

    // rows across all tables match the source, headers included once per table
    const allRows = (await collect(readRows(merged, { table: 'all' }))).filter((r) => r.rowNumber !== 1);
    assert.equal(allRows.length, 1050);
    allRows.forEach((row, i) => assert.equal(row.values[0], String(i)));

    // exact same sequence the separate parts would give when concatenated
    const fromParts = [];
    for (const part of manifest.parts) {
      const rows = await collect(readRows(join(setDir, part.file)));
      for (const row of rows) if (row.rowNumber !== 1) fromParts.push(row.values);
    }
    assert.deepEqual(allRows.map((r) => r.values), fromParts);

    // no page break between parts when asked
    const noBreak = join(dir, 'merged-nobreak.docx');
    await mergeSet(join(setDir, 'manifest.json'), noBreak, { pageBreak: false });
    assert.equal((await collect(readBlocks(noBreak))).filter((e) => e.type === 'pagebreak').length, 0);

    // merge verifies hashes by default
    appendFileSync(join(setDir, 'part-0002.docx'), Buffer.from('x'));
    await assert.rejects(() => mergeSet(join(setDir, 'manifest.json'), join(dir, 'bad.docx')), /size mismatch/);
    assert.equal(existsSync(join(dir, 'bad.docx')), false);
  } finally {
    cleanup();
  }
});

test('loadManifest: rejects things that are not wordfold/1 manifests', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const bad = join(dir, 'manifest.json');
    writeFileSync(bad, JSON.stringify({ format: 'sheetfold/1', parts: [] }));
    assert.throws(() => loadManifest(bad), /not a wordfold\/1 manifest/);
    writeFileSync(bad, JSON.stringify({ format: 'wordfold/1' }));
    assert.throws(() => loadManifest(bad), /no parts array/);
    writeFileSync(bad, 'not json');
    assert.throws(() => loadManifest(bad));
  } finally {
    cleanup();
  }
});

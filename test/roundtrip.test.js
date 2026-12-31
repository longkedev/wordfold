import test from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { writeDocx, writeTableDoc, readBlocks, readRows, readParagraphs, listTables } from '../src/index.js';

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-roundtrip-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

async function collect(iterable) {
  const out = [];
  for await (const item of iterable) out.push(item);
  return out;
}

test('roundtrip: headings, paragraphs, tables and page breaks survive write -> read', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = join(dir, 'doc.docx');
    const stats = await writeDocx(
      [
        { type: 'heading', level: 1, text: '季度报告 & <2026>' },
        { type: 'paragraph', text: '第一行\n第二行\t制表符', bold: true },
        { type: 'heading', level: 3, text: '明细' },
        { type: 'paragraph', text: '  保留前后空格  ' },
        { type: 'pagebreak' },
        {
          type: 'table',
          header: ['id', 'name', 'note'],
          rows: [
            [1, '张三', 'a<b>&c'],
            [2, '', null],
            [3, true, 'line1\nline2'],
          ],
        },
        { type: 'paragraph', text: '表后段落' },
        { type: 'table', rows: [['只有一行']] },
        { type: 'table', rows: [] }, // no header, no rows: nothing is emitted
        { type: 'heading', level: 6, text: '六级标题' },
      ],
      { out: file },
    );

    assert.equal(stats.headings, 3);
    assert.equal(stats.tables, 2);
    assert.equal(stats.rows, 4);
    assert.ok(stats.bytes > 0);
    assert.match(stats.sha256, /^[0-9a-f]{64}$/);

    const blocks = await collect(readBlocks(file));
    assert.deepEqual(blocks, [
      { type: 'heading', level: 1, text: '季度报告 & <2026>', style: 'Heading1' },
      { type: 'paragraph', text: '第一行\n第二行\t制表符', style: null },
      { type: 'heading', level: 3, text: '明细', style: 'Heading3' },
      { type: 'paragraph', text: '  保留前后空格  ', style: null },
      { type: 'pagebreak' },
      { type: 'tableStart', tableIndex: 0, columns: 3 },
      { type: 'row', tableIndex: 0, rowNumber: 1, values: ['id', 'name', 'note'] },
      { type: 'row', tableIndex: 0, rowNumber: 2, values: ['1', '张三', 'a<b>&c'] },
      { type: 'row', tableIndex: 0, rowNumber: 3, values: ['2', '', ''] },
      { type: 'row', tableIndex: 0, rowNumber: 4, values: ['3', 'true', 'line1\nline2'] },
      { type: 'tableEnd', tableIndex: 0, rows: 4 },
      { type: 'paragraph', text: '表后段落', style: null },
      { type: 'tableStart', tableIndex: 1, columns: 1 },
      { type: 'row', tableIndex: 1, rowNumber: 1, values: ['只有一行'] },
      { type: 'tableEnd', tableIndex: 1, rows: 1 },
      { type: 'heading', level: 6, text: '六级标题', style: 'Heading6' },
    ]);

    assert.deepEqual(await listTables(file), [
      { index: 0, rows: 4, columns: 3 },
      { index: 1, rows: 1, columns: 1 },
    ]);
  } finally {
    cleanup();
  }
});

test('roundtrip: readBlocks output pipes straight back into writeDocx (streaming copy)', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const first = join(dir, 'first.docx');
    const second = join(dir, 'second.docx');
    await writeDocx(
      (async function* () {
        yield { type: 'heading', level: 2, text: 'Copy me' };
        yield { type: 'paragraph', text: 'para one' };
        yield { type: 'tableStart', columns: 2 };
        yield { type: 'row', values: ['a', 'b'] };
        yield { type: 'row', values: ['c', 'd'] };
        yield { type: 'tableEnd' };
        yield { type: 'pagebreak' };
        yield { type: 'paragraph', text: 'after break' };
        yield { type: 'heading', level: 1, text: '尾' };
      })(),
      { out: first },
    );
    await writeDocx(readBlocks(first), { out: second });
    const a = await collect(readBlocks(first));
    const b = await collect(readBlocks(second));
    assert.deepEqual(b, a);
  } finally {
    cleanup();
  }
});

test('writeTableDoc: header row, empty cells and table selection', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = join(dir, 'table.docx');
    const rows = [
      [1, 'alpha', 'x'],
      [2, '', 'y'],
      [3, 'gamma', ''],
    ];
    const stats = await writeTableDoc(rows, { out: file, header: ['id', 'name', 'v'], title: 'Title' });
    assert.equal(stats.rows, 3);
    assert.equal(stats.tables, 1);
    assert.equal(stats.headings, 1);

    const got = await collect(readRows(file));
    assert.deepEqual(
      got.map((r) => r.values),
      [
        ['id', 'name', 'v'],
        ['1', 'alpha', 'x'],
        ['2', '', 'y'],
        ['3', 'gamma', ''],
      ],
    );
    assert.deepEqual(got.map((r) => r.rowNumber), [1, 2, 3, 4]);
    assert.ok(got.every((r) => r.tableIndex === 0));

    // Buffer input and table selection
    const buf = readFileSync(file);
    const fromBuffer = await collect(readRows(buf, { table: 0 }));
    assert.equal(fromBuffer.length, 4);
    assert.deepEqual(await collect(readRows(file, { table: 1 })), []);

    const paras = await collect(readParagraphs(file));
    assert.deepEqual(paras, [{ type: 'heading', level: 1, text: 'Title', style: 'Heading1' }]);

    // row wider than the declared columns still round-trips
    const wide = join(dir, 'wide.docx');
    await writeTableDoc([['a', 'b', 'c', 'd']], { out: wide, columns: 2 });
    assert.deepEqual((await collect(readRows(wide)))[0].values, ['a', 'b', 'c', 'd']);
    // shorter row is padded with empty cells up to the declared columns
    const narrow = join(dir, 'narrow.docx');
    await writeTableDoc([['only']], { out: narrow, columns: 3 });
    assert.deepEqual((await collect(readRows(narrow)))[0].values, ['only', '', '']);
  } finally {
    cleanup();
  }
});

test('writeDocx: async generators are consumed lazily, memory does not depend on row count', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = join(dir, 'lazy.docx');
    let produced = 0;
    async function* rows() {
      for (let i = 0; i < 5000; i++) {
        produced++;
        yield [i, `user-${i}`, i % 2 ? '广州' : '杭州'];
      }
    }
    const stats = await writeTableDoc(rows(), { out: file, header: ['id', 'user', 'city'] });
    assert.equal(produced, 5000);
    assert.equal(stats.rows, 5000);
    const got = await collect(readRows(file));
    assert.equal(got.length, 5001);
    assert.deepEqual(got[5000].values, ['4999', 'user-4999', '广州']);
  } finally {
    cleanup();
  }
});

test('writeDocx: invalid input fails loudly and leaves no partial file behind', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const missingOut = join(dir, 'none.docx');
    await assert.rejects(() => writeDocx([{ type: 'paragraph', text: 'x' }], {}), /requires an `out`/);
    assert.equal(existsSync(missingOut), false);

    const badBlocks = join(dir, 'bad.docx');
    await assert.rejects(() => writeDocx(123, { out: badBlocks }), TypeError);
    assert.equal(existsSync(badBlocks), false);

    const badRow = join(dir, 'bad-row.docx');
    await assert.rejects(
      () => writeDocx([{ type: 'table', rows: ['not-an-array'] }], { out: badRow }),
      /row must be an array/,
    );
    assert.equal(existsSync(badRow), false);

    const unknown = join(dir, 'unknown.docx');
    await assert.rejects(() => writeDocx([{ type: 'chart' }], { out: unknown }), /unknown block type/);
    assert.equal(existsSync(unknown), false);

    const badColumns = join(dir, 'bad-cols.docx');
    await assert.rejects(
      () => writeDocx([{ type: 'table', columns: 0, rows: [[1]] }], { out: badColumns }),
      /columns must be a positive integer/,
    );
    assert.equal(existsSync(badColumns), false);

    // A row generator that throws halfway must not leave a half-written file
    const exploding = join(dir, 'boom.docx');
    async function* boom() {
      for (let i = 0; i < 100; i++) {
        if (i === 60) throw new Error('upstream died');
        yield [i, 'x'.repeat(200)];
      }
    }
    await assert.rejects(() => writeTableDoc(boom(), { out: exploding }), /upstream died/);
    assert.equal(existsSync(exploding), false);
  } finally {
    cleanup();
  }
});

test('writeDocx: control characters are stripped, large text is preserved, zip entries are standard', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = join(dir, 'text.docx');
    const long = '长'.repeat(60_000);
    await writeTableDoc([[1, `a\u0000b\u0001c`, `x\ty`, long]], { out: file });
    const rows = await collect(readRows(file));
    assert.deepEqual(rows[0].values.slice(0, 3), ['1', 'abc', 'x\ty']);
    assert.equal(rows[0].values[3].length, 60_000);

    // Every zip entry must use a standard local header (no bit-3 data descriptors).
    const buf = readFileSync(file);
    const names = [];
    let pos = 0;
    while (pos + 30 <= buf.length && buf.readUInt32LE(pos) === 0x04034b50) {
      const flags = buf.readUInt16LE(pos + 6);
      const method = buf.readUInt16LE(pos + 8);
      const compSize = buf.readUInt32LE(pos + 18);
      const nameLen = buf.readUInt16LE(pos + 26);
      const extraLen = buf.readUInt16LE(pos + 28);
      names.push(buf.toString('utf8', pos + 30, pos + 30 + nameLen));
      assert.equal(flags & 0x0008, 0, 'data descriptor bit must not be set');
      assert.ok(method === 0 || method === 8);
      pos += 30 + nameLen + extraLen + compSize;
    }
    for (const required of [
      '[Content_Types].xml',
      '_rels/.rels',
      'word/document.xml',
      'word/styles.xml',
      'word/settings.xml',
      'word/_rels/document.xml.rels',
    ]) {
      assert.ok(names.includes(required), `missing entry ${required}`);
    }

    // deterministic output when mtime is pinned
    const a = join(dir, 'a.docx');
    const b = join(dir, 'b.docx');
    const when = new Date('2026-01-02T03:04:06Z');
    const sa = await writeTableDoc([[1, 'x']], { out: a, mtime: when });
    const sb = await writeTableDoc([[1, 'x']], { out: b, mtime: when });
    assert.equal(sa.sha256, sb.sha256);
  } finally {
    cleanup();
  }
});

test('readParagraphs: includeEmpty exposes empty paragraphs', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = join(dir, 'empty.docx');
    await writeDocx(
      [{ type: 'paragraph', text: 'one' }, { type: 'paragraph', text: '' }, { type: 'paragraph', text: 'two' }],
      { out: file },
    );
    const compact = await collect(readParagraphs(file));
    assert.deepEqual(compact.map((p) => p.text), ['one', 'two']);
    const full = await collect(readParagraphs(file, { includeEmpty: true }));
    assert.deepEqual(full.map((p) => p.text), ['one', '', 'two']);
  } finally {
    cleanup();
  }
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

import {
  renderTemplate,
  compileRow,
  writeDocx,
  writeTableDoc,
  readRows,
  readBlocks,
  scanZip,
  readZipEntryText,
  ZipWriter,
} from '../src/index.js';

const CLI = fileURLToPath(new URL('../bin/wordfold.js', import.meta.url));

function tempDir() {
  return mkdtempSync(join(tmpdir(), 'wordfold-template-test-'));
}

async function readRowsOf(file, options) {
  const rows = [];
  for await (const row of readRows(file, options)) rows.push(row.values);
  return rows;
}

async function zipEntries(file) {
  const map = new Map();
  await scanZip(file, (name, chunk) => {
    let arr = map.get(name);
    if (!arr) map.set(name, (arr = []));
    if (chunk && chunk.length) arr.push(Buffer.from(chunk));
  });
  return map;
}

async function rewriteZip(src, dst, entryName, transform) {
  const entries = await zipEntries(src);
  const zip = new ZipWriter(dst);
  for (const [name, chunks] of entries) {
    const push = zip.beginEntry(name);
    if (name === entryName) {
      push(transform(Buffer.concat(chunks).toString('utf8')), true);
    } else {
      for (const chunk of chunks) push(chunk, false);
      push('', true);
    }
  }
  zip.end();
}

test('renderTemplate: repeats the template row per record, keeps header and following content', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeDocx(
      (async function* () {
        yield { type: 'heading', level: 1, text: 'Invoice' };
        yield { type: 'table', header: ['Name', 'Qty', 'Note'], rows: [['${name}', '${qty}', '${note}']] };
        yield { type: 'paragraph', text: 'Static closing paragraph.' };
      })(),
      { out: tpl },
    );

    const result = await renderTemplate(
      tpl,
      [
        { name: 'Alice', qty: 2, note: 'ok' },
        { name: 'Bob & <Sons>', qty: 0, note: '' },
        { name: '张三', qty: 12, note: 'zh' },
      ],
      { out },
    );

    assert.equal(result.rows, 3);
    assert.deepEqual(result.placeholders, ['name', 'qty', 'note']);
    assert.equal(result.table, 0);
    assert.deepEqual(await readRowsOf(out), [
      ['Name', 'Qty', 'Note'],
      ['Alice', '2', 'ok'],
      ['Bob & <Sons>', '0', ''],
      ['张三', '12', 'zh'],
    ]);
    const blocks = [];
    for await (const block of readBlocks(out)) blocks.push(block.type);
    assert.deepEqual(blocks, ['heading', 'tableStart', 'row', 'row', 'row', 'row', 'tableEnd', 'paragraph']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: supports {{ field }}, dotted paths, missing fields and strict mode', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeTableDoc([['{{ name }}', '${missing}', '${user.city}']], { out: tpl, header: ['A', 'B', 'C'] });

    await renderTemplate(tpl, [{ user: { city: '杭州' }, name: 'Ann' }], { out });
    assert.deepEqual(await readRowsOf(out), [
      ['A', 'B', 'C'],
      ['Ann', '', '杭州'],
    ]);

    await assert.rejects(
      () => renderTemplate(tpl, [{ user: { city: '杭州' }, name: 'Ann' }], { out: join(dir, 'strict.docx'), strict: true }),
      (err) => err.code === 'ERR_TEMPLATE_MISSING_FIELD' && /missing/.test(err.message),
    );
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: replaces placeholders split across Word runs and keeps the first run formatting', async () => {
  const dir = tempDir();
  try {
    const base = join(dir, 'base.docx');
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeTableDoc([['${name}', '{{ note }}']], { out: base, header: ['Name', 'Note'] });
    await rewriteZip(base, tpl, 'word/document.xml', (xml) => {
      const a = '<w:r><w:t xml:space="preserve">${name}</w:t></w:r>';
      const b = '<w:r><w:t xml:space="preserve">{{ note }}</w:t></w:r>';
      assert.ok(xml.includes(a) && xml.includes(b), 'expected writer runs in the fixture');
      return xml
        .replace(a, '<w:r><w:rPr><w:b/></w:rPr><w:t>${na</w:t></w:r><w:r><w:t>me}</w:t></w:r>')
        .replace(b, '<w:r><w:rPr><w:i/></w:rPr><w:t>{{ no</w:t></w:r><w:r><w:t>te }}</w:t></w:r>');
    });

    const result = await renderTemplate(tpl, [{ name: 'Alice', note: 'hello' }], { out });
    assert.deepEqual(result.placeholders, ['name', 'note']);
    assert.deepEqual(await readRowsOf(out), [
      ['Name', 'Note'],
      ['Alice', 'hello'],
    ]);
    const xml = await readZipEntryText(out, 'word/document.xml');
    assert.match(xml, /<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>Alice<\/w:t>/);
    assert.match(xml, /<w:rPr><w:i\/><\/w:rPr><w:t[^>]*>hello<\/w:t>/);
    assert.ok(!xml.includes('${') && !xml.includes('{{'));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: newlines become line breaks, tabs become tabs, XML characters are escaped', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeTableDoc([['${note}', '${raw}']], { out: tpl, header: ['Note', 'Raw'] });
    await renderTemplate(
      tpl,
      [{ note: 'line1\nline2\r\nline3', raw: 'a\tb & <c> "d"' }],
      { out },
    );
    assert.deepEqual(await readRowsOf(out), [
      ['Note', 'Raw'],
      ['line1\nline2\nline3', 'a\tb & <c> "d"'],
    ]);
    const xml = await readZipEntryText(out, 'word/document.xml');
    assert.ok(xml.includes('<w:br/>'));
    assert.ok(xml.includes('<w:tab/>'));
    assert.ok(xml.includes('&amp; &lt;c&gt;'));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: an empty dataset removes the template row but keeps the header', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeTableDoc([['${name}', '${qty}']], { out: tpl, header: ['Name', 'Qty'] });
    const result = await renderTemplate(tpl, [], { out });
    assert.equal(result.rows, 0);
    assert.deepEqual(await readRowsOf(out), [['Name', 'Qty']]);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: table option picks the table that contains the placeholder row', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    await writeDocx(
      (async function* () {
        yield { type: 'table', header: ['A', 'B'], rows: [['1', '2']] };
        yield { type: 'paragraph', text: 'between' };
        yield { type: 'table', header: ['X', 'Y'], rows: [['${x}', '${y}']] };
      })(),
      { out: tpl },
    );

    await assert.rejects(
      () => renderTemplate(tpl, [{ x: 'a', y: 'b' }], { out: join(dir, 'bad.docx'), table: 0 }),
      (err) => err.code === 'ERR_NO_TEMPLATE_ROW' && /table 0/.test(err.message),
    );

    const out = join(dir, 'out.docx');
    const result = await renderTemplate(tpl, [{ x: 'a', y: 'b' }], { out, table: 1 });
    assert.equal(result.table, 1);
    assert.deepEqual(await readRowsOf(out, { table: 0 }), [
      ['A', 'B'],
      ['1', '2'],
    ]);
    assert.deepEqual(await readRowsOf(out, { table: 1 }), [
      ['X', 'Y'],
      ['a', 'b'],
    ]);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: large template document spanning many chunks keeps static rows intact', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    const staticRows = Array.from({ length: 800 }, (_, i) => [`S${i}`, `static ${i}`, 'x'.repeat(24)]);
    await writeDocx(
      (async function* () {
        yield { type: 'table', header: ['A', 'B', 'C'], rows: staticRows };
        yield { type: 'paragraph', text: 'Middle paragraph. '.repeat(200) };
        yield { type: 'table', header: ['Name', 'Qty'], rows: [['${name}', '${qty}']] };
        yield { type: 'paragraph', text: 'End paragraph. '.repeat(200) };
      })(),
      { out: tpl },
    );

    const result = await renderTemplate(tpl, [{ name: 'A', qty: 1 }, { name: 'B', qty: 2 }], { out });
    assert.equal(result.table, 1);
    const first = await readRowsOf(out, { table: 0 });
    assert.equal(first.length, 801);
    assert.deepEqual(first[0], ['A', 'B', 'C']);
    assert.deepEqual(first[800], ['S799', 'static 799', 'x'.repeat(24)]);
    assert.deepEqual(await readRowsOf(out, { table: 1 }), [
      ['Name', 'Qty'],
      ['A', '1'],
      ['B', '2'],
    ]);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: array records with columns, async iterable, repeated header stays intact', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeTableDoc([['${name}', '${qty}']], { out: tpl, header: ['Name', 'Qty'] });
    async function* records() {
      for (let i = 0; i < 2000; i++) yield [`row-${i}`, i];
    }
    const result = await renderTemplate(tpl, records(), { out, columns: ['name', 'qty'] });
    assert.equal(result.rows, 2000);
    const rows = await readRowsOf(out);
    assert.equal(rows.length, 2001);
    assert.deepEqual(rows[0], ['Name', 'Qty']);
    assert.deepEqual(rows[1], ['row-0', '0']);
    assert.deepEqual(rows[2000], ['row-1999', '1999']);
    const xml = await readZipEntryText(out, 'word/document.xml');
    assert.ok(xml.includes('<w:tblHeader/>'));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: copies all other package parts byte-for-byte', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    const out = join(dir, 'out.docx');
    await writeTableDoc([['${name}']], { out: tpl, header: ['Name'] });
    await renderTemplate(tpl, [{ name: 'A' }, { name: 'B' }], { out });

    const a = await zipEntries(tpl);
    const b = await zipEntries(out);
    assert.deepEqual([...b.keys()], [...a.keys()]);
    for (const [name, chunks] of a) {
      if (name === 'word/document.xml') continue;
      assert.deepEqual(Buffer.concat(b.get(name)), Buffer.concat(chunks), `${name} should be untouched`);
    }
    assert.notDeepEqual(Buffer.concat(b.get('word/document.xml')), Buffer.concat(a.get('word/document.xml')));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderTemplate: explicit errors for a template without placeholders and for bad input', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    await writeTableDoc([['plain', 'row']], { out: tpl, header: ['A', 'B'] });
    await assert.rejects(
      () => renderTemplate(tpl, [{ a: 1 }], { out: join(dir, 'out.docx') }),
      (err) => err.code === 'ERR_NO_TEMPLATE_ROW' && /placeholder/.test(err.message),
    );
    await assert.rejects(() => renderTemplate(tpl, 42, { out: join(dir, 'out2.docx') }), /records must be an iterable/);
    await assert.rejects(() => renderTemplate(tpl, [], {}), /requires an `out`/);
    await assert.rejects(() => renderTemplate(tpl, [], { out: tpl }), /different files/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('compileRow: does not match a placeholder split across table cells', () => {
  const acrossCells =
    '<w:tr><w:tc><w:p><w:r><w:t>${na</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:p><w:r><w:t>me}</w:t></w:r></w:p></w:tc></w:tr>';
  assert.equal(compileRow(acrossCells), null);
  const insideCell =
    '<w:tr><w:tc><w:p><w:r><w:t>${na</w:t></w:r><w:r><w:t>me}</w:t></w:r></w:p></w:tc></w:tr>';
  const compiled = compileRow(insideCell);
  assert.deepEqual(compiled.fields, ['name']);
});

test('CLI render: CSV and JSONL input, exit codes and error message', async () => {
  const dir = tempDir();
  try {
    const tpl = join(dir, 'tpl.docx');
    await writeTableDoc([['${name}', '${qty}']], { out: tpl, header: ['Name', 'Qty'] });
    const csv = join(dir, 'data.csv');
    const jsonl = join(dir, 'data.jsonl');
    writeFileSync(csv, 'name,qty\n"Smith, John",2\n李四,5\n');
    writeFileSync(jsonl, '{"name":"Ann","qty":1}\n{"name":"Ben","qty":2}\n');

    const outCsv = join(dir, 'out-csv.docx');
    let run = spawnSync(process.execPath, [CLI, 'render', tpl, csv, '--out', outCsv], { encoding: 'utf8' });
    assert.equal(run.status, 0, run.stderr);
    assert.match(run.stdout, /rows\s*: 2/);
    assert.deepEqual(await readRowsOf(outCsv), [
      ['Name', 'Qty'],
      ['Smith, John', '2'],
      ['李四', '5'],
    ]);

    const outJsonl = join(dir, 'out-jsonl.docx');
    run = spawnSync(process.execPath, [CLI, 'render', tpl, jsonl, '--out', outJsonl], { encoding: 'utf8' });
    assert.equal(run.status, 0, run.stderr);
    assert.deepEqual(await readRowsOf(outJsonl), [
      ['Name', 'Qty'],
      ['Ann', '1'],
      ['Ben', '2'],
    ]);

    run = spawnSync(process.execPath, [CLI, 'render', csv, jsonl, '--out', join(dir, 'x.docx')], { encoding: 'utf8' });
    assert.notEqual(run.status, 0);
    assert.match(run.stderr, /error:/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

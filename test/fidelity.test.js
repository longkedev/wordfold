// Format-fidelity tests for the template renderer.
//
// The contract: rendering never rebuilds the document. Every part that holds no placeholder is
// copied unchanged, and in the parts that are edited only the `<w:t>` text differs — table
// properties, cell shading, row heights, run formatting, paragraph alignment, section setup,
// headers and footers stay exactly as the template author drew them.

import test from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';

import {
  renderTemplate,
  writeDocx,
  writeTableDoc,
  readRows,
  readZipEntryText,
  scanZip,
  ZipWriter,
} from '../src/index.js';

const FIXTURES = fileURLToPath(new URL('./fixtures/', import.meta.url));
const INVOICE = `${FIXTURES}invoice-template.docx`;
const CLI = fileURLToPath(new URL('../bin/wordfold.js', import.meta.url));

async function zipEntries(file) {
  const map = new Map();
  await scanZip(file, (name, chunk) => {
    let entry = map.get(name);
    if (!entry) {
      entry = { chunks: [], ended: false };
      map.set(name, entry);
    }
    if (chunk && chunk.length) entry.chunks.push(Buffer.from(chunk));
    if (chunk && chunk.length === 0) entry.ended = true;
  });
  for (const entry of map.values()) entry.buffer = Buffer.concat(entry.chunks);
  return map;
}

async function rewriteEntries(src, dst, transforms) {
  const entries = await zipEntries(src);
  const zip = new ZipWriter(dst);
  for (const [name, entry] of entries) {
    const push = zip.beginEntry(name);
    const transform = transforms[name];
    if (transform) {
      push(transform(entry.buffer.toString('utf8')), true);
    } else {
      for (const chunk of entry.chunks) push(chunk, false);
      push('', true);
    }
  }
  zip.end();
}

async function readRowsOf(file, options) {
  const rows = [];
  for await (const row of readRows(file, options)) rows.push({ tableIndex: row.tableIndex, values: row.values });
  return rows;
}

function block(xml, tag) {
  const m = new RegExp(`<${tag}\\b[^>]*>[\\s\\S]*?</${tag}>`).exec(xml);
  return m ? m[0] : null;
}

function count(text, pattern) {
  return (text.match(new RegExp(pattern, 'g')) || []).length;
}

const tempFile = (name) => `${FIXTURES}../../.tmp-${process.pid}-${name}`;

test('fidelity: scalars fill body/header/summary in place and the data row loops', async (t) => {
  const out = tempFile('invoice-out.docx');
  t.after(async () => {
    const { rmSync } = await import('node:fs');
    rmSync(out, { force: true });
  });
  const result = await renderTemplate(
    INVOICE,
    [
      { name: '打印纸 A4', qty: 10, price: '35.00', note: '加急' },
      { name: '硒鼓', qty: 2, price: '580.00', note: '原装' },
    ],
    { out, vars: { customer: '某某科技有限公司', period: '2026年12月', total: '1,230.00' } },
  );

  assert.equal(result.rows, 2);
  assert.equal(result.table, 0);
  assert.deepEqual(result.placeholders, ['name', 'qty', 'price', 'note']);
  assert.deepEqual([...result.vars].sort(), ['customer', 'period', 'total']);
  assert.deepEqual(result.parts, ['word/document.xml', 'word/header1.xml', 'word/footer1.xml']);

  const table = (await readRowsOf(out)).map((r) => r.values);
  assert.deepEqual(table, [
    ['明细表 2026年12月'],
    ['商品', '数量', '单价', '备注'],
    ['打印纸 A4', '10', '35.00', '加急'],
    ['硒鼓', '2', '580.00', '原装'],
    ['合计', '1,230.00', ''],
  ]);

  const doc = await readZipEntryText(out, 'word/document.xml');
  const header = await readZipEntryText(out, 'word/header1.xml');
  const footer = await readZipEntryText(out, 'word/footer1.xml');
  const templateDoc = await readZipEntryText(INVOICE, 'word/document.xml');

  // Header scalar replaced, footer placeholder left untouched because no value was supplied.
  assert.match(header, /客户：某某科技有限公司/);
  assert.ok(!header.includes('${'));
  assert.match(footer, /第 \$\{page\} 页 · 模板页脚/);

  // The red body-paragraph run kept its colour; the value sits inside that same run.
  assert.match(
    doc,
    /<w:r><w:rPr>(?:(?!<\/w:rPr>).)*C00000(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t[^>]*>某某科技有限公司<\/w:t><\/w:r>/,
  );

  // Cloned rows: shading, row height, bold first cell, right-aligned price — per clone.
  assert.equal(count(doc, 'w:fill="FFF2CC"'), 2 * 4, 'cell shading is present on both cloned rows');
  assert.equal(count(doc, 'w:trHeight w:val="480"'), 2, 'row height is present on both cloned rows');
  assert.equal(count(doc, '<w:jc w:val="right"/>'), 2, 'price alignment is present on both cloned rows');
  // The prototype row's one bold run became two cloned bold runs: +1 overall.
  assert.equal(count(doc, '<w:b/>'), count(templateDoc, '<w:b/>') + 1, 'only the cloned name cells add a bold run');
  assert.match(doc, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">打印纸 A4<\/w:t>/);
  assert.match(doc, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">硒鼓<\/w:t>/);

  // Structure that is not text is untouched: section setup and table properties are identical.
  assert.equal(block(doc, 'w:sectPr'), block(templateDoc, 'w:sectPr'));
  assert.equal(block(doc, 'w:tblPr'), block(templateDoc, 'w:tblPr'));
  assert.equal(block(doc, 'w:tblGrid'), block(templateDoc, 'w:tblGrid'));
  assert.match(doc, /<w:tblStyle w:val="TableGrid"\/>/);
});

test('fidelity: every part without a placeholder is identical, entry order is kept', async (t) => {
  const out = tempFile('invoice-parts.docx');
  t.after(async () => {
    const { rmSync } = await import('node:fs');
    rmSync(out, { force: true });
  });
  await renderTemplate(
    INVOICE,
    [{ name: 'A', qty: 1, price: '1', note: '' }],
    { out, vars: { customer: 'C', period: 'P', total: 'T' } },
  );

  const before = await zipEntries(INVOICE);
  const after = await zipEntries(out);
  assert.deepEqual([...after.keys()], [...before.keys()], 'zip entry order is preserved');

  const edited = new Set(['word/document.xml', 'word/header1.xml', 'word/footer1.xml']);
  for (const [name, entry] of before) {
    if (edited.has(name)) continue;
    assert.ok(after.get(name).buffer.equals(entry.buffer), `${name} must be byte-identical`);
  }
  for (const name of edited) assert.ok(!after.get(name).buffer.equals(before.get(name).buffer), `${name} changed`);
});

test('fidelity: placeholders split across runs in a header still resolve and keep the run', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-fidelity-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const tpl = join(dir, 'tpl.docx');
  const out = join(dir, 'out.docx');

  await rewriteEntries(INVOICE, tpl, {
    'word/header1.xml': (xml) =>
      xml.replace(
        /<w:t[^>]*>客户：\$\{customer\}<\/w:t>/,
        '<w:t xml:space="preserve">客户：${cus</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">tomer}</w:t>',
      ),
  });
  await renderTemplate(tpl, [{ name: 'A', qty: 1, price: '1', note: '' }], {
    out,
    vars: { customer: '某某科技有限公司', period: 'P', total: 'T' },
  });
  const header = await readZipEntryText(out, 'word/header1.xml');
  assert.match(header, /客户：某某科技有限公司/);
  assert.ok(!header.includes('${'));
});

test('row selection: the row with the most placeholders is the prototype, not a title/summary row', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-rowsel-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const tpl = join(dir, 'tpl.docx');
  const out = join(dir, 'out.docx');

  await writeDocx(
    (async function* () {
      yield {
        type: 'table',
        header: ['A', 'B', 'C'],
        rows: [
          ['Title ${period}', '', ''],
          ['${a}', '${b}', '${c}'],
          ['Sum ${total}', '', ''],
        ],
      };
    })(),
    { out: tpl },
  );
  const result = await renderTemplate(tpl, [{ a: '1', b: '2', c: '3' }, { a: '4', b: '5', c: '6' }], {
    out,
    vars: { period: '2026-12', total: '21' },
  });
  assert.equal(result.table, 0);
  assert.deepEqual(result.placeholders, ['a', 'b', 'c']);
  assert.deepEqual(
    (await readRowsOf(out)).map((r) => r.values),
    [
      ['A', 'B', 'C'],
      ['Title 2026-12', '', ''],
      ['1', '2', '3'],
      ['4', '5', '6'],
      ['Sum 21', '', ''],
    ],
  );
});

test('row selection: ${#rows} marker overrides the heuristic and is stripped from output', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-marker-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const tpl = join(dir, 'tpl.docx');
  const out = join(dir, 'out.docx');

  await writeTableDoc([['${a} ${#rows}', '${b}'], ['${x}', '${y}', '${z}']], { out: tpl, header: ['A', 'B'] });
  const result = await renderTemplate(tpl, [{ a: 'one', b: 'two' }, { a: 'three', b: 'four' }], { out });
  assert.equal(result.rows, 2);
  assert.deepEqual(result.placeholders, ['a', 'b']);
  const rows = (await readRowsOf(out)).map((r) => r.values);
  assert.deepEqual(rows, [
    ['A', 'B'],
    ['one ', 'two'],
    ['three ', 'four'],
    ['${x}', '${y}', '${z}'],
  ]);
  const xml = await readZipEntryText(out, 'word/document.xml');
  assert.ok(!xml.includes('#rows'));
});

test('row selection: explicit row option wins; row indexes all rows of the table (header is row 0)', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-ropt-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const tpl = join(dir, 'tpl.docx');
  const out = join(dir, 'out.docx');

  await writeTableDoc(
    [
      ['${one}', '', ''],
      ['${a}', '${b}', '${c}'],
    ],
    { out: tpl, header: ['A', 'B', 'C'] },
  );
  const result = await renderTemplate(tpl, [{ one: 'X' }], { out, row: 1 });
  assert.deepEqual(result.placeholders, ['one']);
  const rows = (await readRowsOf(out)).map((r) => r.values);
  assert.deepEqual(rows, [
    ['A', 'B', 'C'],
    ['X', '', ''],
    ['${a}', '${b}', '${c}'],
  ]);
});

test('strict mode: a missing scalar value throws ERR_TEMPLATE_MISSING_VAR; non-strict leaves it literal', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-strict-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  await assert.rejects(
    () =>
      renderTemplate(INVOICE, [{ name: 'A', qty: 1, price: '1', note: '' }], {
        out: join(dir, 'strict.docx'),
        vars: { customer: 'C', period: 'P' },
        strict: true,
      }),
    (err) => err.code === 'ERR_TEMPLATE_MISSING_VAR' && /\$\{total\}/.test(err.message),
  );

  const out = join(dir, 'lenient.docx');
  await renderTemplate(INVOICE, [{ name: 'A', qty: 1, price: '1', note: '' }], {
    out,
    vars: { customer: 'C', period: 'P' },
  });
  const doc = await readZipEntryText(out, 'word/document.xml');
  assert.match(doc, /<w:t[^>]*>\$\{total\}<\/w:t>/);
});

test('fidelity: vertically merged prototype rows are rejected instead of silently breaking the layout', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-vmerge-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const base = join(dir, 'base.docx');
  const tpl = join(dir, 'tpl.docx');

  await writeTableDoc([['${name}', '${qty}']], { out: base, header: ['Name', 'Qty'] });
  await rewriteEntries(base, tpl, {
    'word/document.xml': (xml) =>
      xml.replace(
        '<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${name}',
        '<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${name}',
      ),
  });
  await assert.rejects(
    () => renderTemplate(tpl, [{ name: 'A', qty: 1 }], { out: join(dir, 'out.docx') }),
    (err) => err.code === 'ERR_TEMPLATE_MERGED_ROW',
  );
});

test('scalar-only template: vars fill paragraphs with no row loop; no placeholder at all still errors', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-scalar-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const tpl = join(dir, 'letter.docx');
  const out = join(dir, 'out.docx');

  await writeDocx(
    (async function* () {
      yield { type: 'heading', level: 1, text: 'Dear ${name}' };
      yield { type: 'paragraph', text: 'Your balance is ${amount}. Unrelated: ${unknown}.' };
    })(),
    { out: tpl },
  );

  const result = await renderTemplate(tpl, [], { out, vars: { name: 'Alice', amount: '42.00' } });
  assert.equal(result.rows, 0);
  assert.equal(result.table, null);
  assert.deepEqual(result.vars.sort(), ['amount', 'name']);
  const doc = await readZipEntryText(out, 'word/document.xml');
  assert.match(doc, /Dear Alice/);
  assert.match(doc, /Your balance is 42\.00\. Unrelated: \$\{unknown\}\./);

  await writeTableDoc([['plain']], {
    out: join(dir, 'plain.docx'),
    header: ['A'],
  });
  await assert.rejects(
    () => renderTemplate(join(dir, 'plain.docx'), [], { out: join(dir, 'bad.docx'), vars: { x: 1 } }),
    (err) => err.code === 'ERR_NO_TEMPLATE_ROW',
  );
});

test('fidelity: quoted spreadsheets/strings that merely look like placeholders outside rows survive', async (t) => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-literal-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const tpl = join(dir, 'tpl.docx');
  const out = join(dir, 'out.docx');

  await writeTableDoc([['${name}']], { out: tpl, header: ['Name'] });
  const result = await renderTemplate(tpl, [{ name: '`echo ${HOME}`' }], { out });
  assert.equal(result.rows, 1);
  assert.deepEqual((await readRowsOf(out)).map((r) => r.values), [
    ['Name'],
    ['`echo ${HOME}`'],
  ]);
});

test('CLI render: --vars JSON, --vars-file and scalar-only invocation', async (t) => {
  const { mkdtempSync, rmSync, writeFileSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const { spawnSync } = await import('node:child_process');
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-cli-fid-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const csv = join(dir, 'rows.csv');
  writeFileSync(csv, 'name,qty,price,note\nA,1,1.00,first\nB,2,2.00,second\n');
  const varsFile = join(dir, 'vars.json');
  writeFileSync(varsFile, JSON.stringify({ customer: 'C', period: 'P', total: 'T' }));

  const out = join(dir, 'out.docx');
  let run = spawnSync(
    process.execPath,
    [CLI, 'render', INVOICE, csv, '--out', out, '--vars', '{"customer":"C","period":"P","total":"T"}'],
    { encoding: 'utf8' },
  );
  assert.equal(run.status, 0, run.stderr);
  assert.match(run.stdout, /rows\s*: 2/);
  assert.match(run.stdout, /vars\s*: period, customer, total/);
  assert.deepEqual((await readRowsOf(out)).map((r) => r.values), [
    ['明细表 P'],
    ['商品', '数量', '单价', '备注'],
    ['A', '1', '1.00', 'first'],
    ['B', '2', '2.00', 'second'],
    ['合计', 'T', ''],
  ]);

  const out2 = join(dir, 'out2.docx');
  run = spawnSync(process.execPath, [CLI, 'render', INVOICE, '--out', out2, '--vars-file', varsFile], {
    encoding: 'utf8',
  });
  assert.equal(run.status, 0, run.stderr);
  assert.match(run.stdout, /rows\s*: 0/);
  assert.deepEqual((await readRowsOf(out2)).map((r) => r.values), [
    ['明细表 P'],
    ['商品', '数量', '单价', '备注'],
    ['合计', 'T', ''],
  ]);

  run = spawnSync(process.execPath, [CLI, 'render', INVOICE, csv, '--out', join(dir, 'x.docx'), '--vars', '{bad'], {
    encoding: 'utf8',
  });
  assert.notEqual(run.status, 0);
  assert.match(run.stderr, /cannot parse vars/);
});

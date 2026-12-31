import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { openXlsxTable, readWorkbookInfo } from '../src/index.js';
import { buildXlsx, cell, row, DATE_STYLES } from './helpers/make-xlsx.js';

const fixture = (name) => fileURLToPath(new URL(`./fixtures/${name}`, import.meta.url));

async function collect(table) {
  const rows = [];
  for await (const r of table.rows) rows.push(r);
  return rows;
}

test('xlsx: reads a workbook saved by LibreOffice (header, Chinese values, custom date format)', async () => {
  const file = fixture('winners-libreoffice.xlsx');
  const table = await openXlsxTable(file);
  assert.equal(table.sheet, '获奖名单');
  assert.deepEqual(table.sheets, ['获奖名单', '类型']);
  assert.deepEqual(table.header, ['cert_no', 'name', 'competition', 'award', 'teacher', 'date', 'issuer']);
  assert.deepEqual(await collect(table), [
    ['A2026-0001', '张伟', '全国青少年科技创新大赛', '一等奖', '李娜', '2026年12月20日', '某某教育基金会'],
    ['A2026-0002', '王芳', '全国青少年科技创新大赛', '二等奖', '陈明', '2026年12月20日', '某某教育基金会'],
    ['A2026-0003', '李强', '全国青少年科技创新大赛', '三等奖', '赵磊', '2026年12月20日', '某某教育基金会'],
  ]);
  const second = await openXlsxTable(file, { sheet: '类型' });
  assert.equal(second.sheet, '类型');
  assert.deepEqual(second.header, ['col_a', 'col_b', 'col_c', 'col_d', 'col_e', 'col_f', 'col_g', 'col_h']);
  const rows = await collect(second);
  assert.equal(rows.length, 3);
  assert.deepEqual(rows[0], ['内联&<文本>', '42', '富文本组合', 'TRUE', '', '稀疏', '3', '2026-12-20']);
  assert.deepEqual(rows[1], ['第二行', '', '#N/A', '', '12:00', '', '', '3.14']);
  assert.deepEqual(rows[2], ['第五行', '', '', '', '', '', '', '末尾']);
  const info = await readWorkbookInfo(file);
  assert.equal(info.date1904, false);
  assert.deepEqual(info.sheets.map((s) => s.name), ['获奖名单', '类型']);
});

test('xlsx: cell types, sparse cells, blank rows, blank header fallback, date1904', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-xlsx-'));
  try {
    const file = join(dir, 'types.xlsx');
    const shared = [
      'num', 'rich', 'flag', 'err', 'sparse', 'formula', 'when', 'time', 'cn',
      { xml: '<r><rPr><b/></rPr><t>富文本</t></r><r><t xml:space="preserve">组合</t></r><rPh sb="0" eb="1"><t>ignored</t></rPh>' },
      '稀疏值',
    ];
    const si = (text) => shared.findIndex((s) => s === text);
    const headerCells = [
      cell('B1', si('num'), { t: 's' }),
      cell('C1', si('rich'), { t: 's' }),
      cell('D1', si('flag'), { t: 's' }),
      cell('E1', si('err'), { t: 's' }),
      cell('F1', si('sparse'), { t: 's' }),
      cell('G1', si('formula'), { t: 's' }),
      cell('H1', si('when'), { t: 's' }),
      cell('I1', si('time'), { t: 's' }),
      cell('J1', si('cn'), { t: 's' }),
    ];
    const r2 = row(2, [
      [0, cell('A2', 'inline', { t: 'inlineStr', xml: '<is><t>inline &amp; text</t></is>' })],
      [1, cell('B2', 42)],
      [2, cell('C2', shared.length - 2, { t: 's' })],
      [3, cell('D2', 1, { t: 'b' })],
      [4, cell('E2', '#N/A', { t: 'e' })],
      [5, null],
      [6, cell('G2', '', { xml: '<f>1+2</f><v>3</v>' })],
      [7, cell('H2', 46376, { s: 2 })],
      [8, cell('I2', 0.5, { s: 3 })],
      [9, cell('J2', 46376, { s: 1 })],
    ]);
    const r3 = row(3, [[5, cell('F3', si('稀疏值'), { t: 's' })]]);
    const r4 = '<row r="4"/>';
    const r5 = row(5, [[0, cell('A5', 'last', { t: 'inlineStr', xml: '<is><t>last</t></is>' })]]);
    buildXlsx(file, {
      sharedStrings: shared,
      stylesXml: DATE_STYLES,
      sheets: [{ name: 'S', rows: [row(1, headerCells.map((xml, c) => [c + 1, xml])), r2, r3, r4, r5] }],
    });
    const table = await openXlsxTable(file);
    // A1 was absent -> column letter fallback
    assert.deepEqual(table.header, ['A', 'num', 'rich', 'flag', 'err', 'sparse', 'formula', 'when', 'time', 'cn']);
    const rows = await collect(table);
    assert.equal(rows.length, 3, 'the self-closing blank row is skipped');
    assert.deepEqual(rows[0], [
      'inline & text',
      '42',
      '富文本组合',
      'TRUE',
      '#N/A',
      '',
      '3',
      '2026-12-20',
      '12:00',
      '2026年12月20日',
    ]);
    assert.deepEqual(rows[1], ['', '', '', '', '', '稀疏值', '', '', '', '']);
    assert.deepEqual(rows[2], ['last', '', '', '', '', '', '', '', '', '']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('xlsx: 1904 date system, sheet selection errors and missing workbook', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-xlsx-'));
  try {
    const serial = (Date.UTC(2026, 11, 20) - Date.UTC(1904, 0, 1)) / 86_400_000;
    const file = join(dir, 'd1904.xlsx');
    buildXlsx(file, {
      date1904: true,
      stylesXml: DATE_STYLES,
      sheets: [
        { name: 'First', rows: [row(1, [[0, cell('A1', 'date', { t: 'inlineStr', xml: '<is><t>date</t></is>' })]]), row(2, [[0, cell('A2', serial, { s: 2 })]])] },
        { name: 'Two', rows: [row(1, [[0, cell('A1', 'x', { t: 'inlineStr', xml: '<is><t>x</t></is>' })]])] },
      ],
    });
    const table = await openXlsxTable(file);
    assert.deepEqual(await collect(table), [['2026-12-20']]);
    assert.equal((await readWorkbookInfo(file)).date1904, true);
    const second = await openXlsxTable(file, { sheet: 1 });
    assert.equal(second.sheet, 'Two');
    assert.deepEqual(await collect(second), []);
    const byName = await openXlsxTable(file, { sheet: 'Two' });
    assert.equal(byName.sheet, 'Two');

    await assert.rejects(() => openXlsxTable(file, { sheet: 'Nope' }), (err) => err.code === 'ERR_XLSX' && /available: First, Two/.test(err.message));
    await assert.rejects(() => openXlsxTable(file, { sheet: 5 }), (err) => err.code === 'ERR_XLSX' && /out of range/.test(err.message));

    const notXlsx = join(dir, 'not.xlsx');
    // A valid zip without xl/workbook.xml: use a minimal zip built by the helper with no sheets is
    // awkward, so write the simplest PK archive through ZipWriter via buildXlsx internals instead.
    const { ZipWriter } = await import('../src/zip.js');
    const zw = new ZipWriter(notXlsx);
    zw.writeText('hello.txt', 'not a workbook');
    zw.end();
    await assert.rejects(() => openXlsxTable(notXlsx), (err) => err.code === 'ERR_XLSX' && /no xl\/workbook\.xml/.test(err.message));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

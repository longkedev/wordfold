import test from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  renderEach,
  readBlocks,
  readParagraphs,
  readRows,
  readZipEntryText,
  scanZip,
  sha256File,
  writeTableDoc,
} from '../src/index.js';
import { buildXlsx, cell, row, DATE_STYLES } from './helpers/make-xlsx.js';

const fixture = (name) => fileURLToPath(new URL(`./fixtures/${name}`, import.meta.url));
const CLI = fileURLToPath(new URL('../bin/wordfold.js', import.meta.url));
const CERT_TEMPLATE = fixture('certificate-template.docx');

const RECORDS = [
  { cert_no: 'A2026-0001', name: '张伟', competition: '全国青少年科技创新大赛', award: '一等奖', teacher: '李娜', date: '2026年12月20日', issuer: '某某教育基金会' },
  { cert_no: 'A2026-0002', name: '王芳', competition: '全国青少年科技创新大赛', award: '二等奖', teacher: '陈明', date: '2026年12月20日', issuer: '某某教育基金会' },
  { cert_no: 'A2026-0003', name: '李强', competition: '全国青少年科技创新大赛', award: '三等奖', teacher: '赵磊', date: '2026年12月20日', issuer: '某某教育基金会' },
];

async function zipEntries(file) {
  const map = new Map();
  const order = [];
  await scanZip(file, (name, chunk) => {
    let entry = map.get(name);
    if (!entry) {
      entry = { chunks: [] };
      map.set(name, entry);
      order.push(name);
    }
    if (chunk && chunk.length) entry.chunks.push(Buffer.from(chunk));
  });
  const out = new Map();
  for (const [name, entry] of map) out.set(name, Buffer.concat(entry.chunks));
  return { map: out, order };
}

async function textOf(file) {
  let text = '';
  for await (const block of readBlocks(file)) {
    if (block.type === 'row') text += `${block.values.join('\t')}\n`;
    else if (block.type === 'paragraph' || block.type === 'heading') text += `${block.text}\n`;
  }
  return text;
}

function tmp() {
  return mkdtempSync(join(tmpdir(), 'wordfold-batch-test-'));
}

function runCli(args) {
  return spawnSync(process.execPath, [CLI, ...args], { encoding: 'utf8' });
}

function writeWinnersXlsx(file, records = RECORDS) {
  const header = ['cert_no', 'name', 'competition', 'award', 'teacher', 'date', 'issuer'];
  records = records.map((rec) => (Array.isArray(rec) ? rec : header.map((h) => rec[h] ?? '')));
  const shared = [...header];
  const index = new Map(shared.map((s, i) => [s, i]));
  const intern = (s) => {
    if (!index.has(s)) {
      index.set(s, shared.length);
      shared.push(s);
    }
    return index.get(s);
  };
  const rows = [`<row r="1">${header.map((h, c) => cell(`${String.fromCharCode(65 + c)}1`, index.get(h), { t: 's' })).join('')}</row>`];
  records.forEach((rec, i) => {
    const r = i + 2;
    rows.push(
      `<row r="${r}">` +
        rec.map((value, c) => {
          const ref = `${String.fromCharCode(65 + c)}${r}`;
          if (c === 5) return cell(ref, 46376, { s: 1 });
          return cell(ref, intern(value), { t: 's' });
        }).join('') +
        '</row>',
    );
  });
  buildXlsx(file, { sharedStrings: shared, stylesXml: DATE_STYLES, sheets: [{ name: '获奖名单', rows }] });
}

test('renderEach: one complete document per record, template formatting preserved', async () => {
  const dir = tmp();
  try {
    const before = readFileSync(CERT_TEMPLATE);
    const res = await renderEach(CERT_TEMPLATE, RECORDS, { outDir: join(dir, 'out'), name: '证书-${cert_no}-${name}.docx' });
    assert.equal(res.count, 3);
    assert.equal(res.errors.length, 0);
    assert.deepEqual(new Set(res.fields), new Set(['name', 'competition', 'award', 'teacher', 'date', 'issuer', 'cert_no']));
    assert.deepEqual(res.files.map((f) => f.name), [
      '证书-A2026-0001-张伟.docx',
      '证书-A2026-0002-王芳.docx',
      '证书-A2026-0003-李强.docx',
    ]);
    assert.equal(readFileSync(CERT_TEMPLATE).equals(before), true, 'template file is not modified');

    // manifest
    const manifest = JSON.parse(readFileSync(res.manifest, 'utf8'));
    assert.equal(manifest.format, 'wordfold-batch/1');
    assert.equal(manifest.documents, 3);
    assert.equal(manifest.errors.length, 0);
    assert.equal(manifest.files[0].file, '证书-A2026-0001-张伟.docx');
    assert.equal(manifest.files[0].values.name, '张伟');
    assert.equal(manifest.files[0].values.date, '2026年12月20日');
    assert.equal(await sha256File(res.files[0].file), res.files[0].sha256);

    // text of each document carries only its own record
    const first = await textOf(res.files[0].file);
    assert.match(first, /兹有 张伟 同学/);
    assert.match(first, /一等奖/);
    assert.match(first, /指导老师：李娜/);
    assert.match(first, /颁发日期：2026年12月20日/);
    assert.match(first, /颁发单位：某某教育基金会/);
    assert.doesNotMatch(first, /\$\{|王芳/);
    const second = await textOf(res.files[1].file);
    assert.match(second, /兹有 王芳 同学/);
    assert.doesNotMatch(second, /张伟/);

    // header/footer placeholders
    const footer = await readZipEntryText(res.files[0].file, 'word/footer1.xml');
    assert.match(footer, /证书编号：A2026-0001/);
    assert.doesNotMatch(footer, /\$\{/);

    // package-level fidelity: entry order, byte-identical parts, media, page border, table layout
    const tpl = await zipEntries(CERT_TEMPLATE);
    const out = await zipEntries(res.files[0].file);
    assert.deepEqual(out.order, tpl.order);
    const changed = tpl.order.filter((name) => !tpl.map.get(name).equals(out.map.get(name)));
    assert.deepEqual(changed.sort(), ['word/document.xml', 'word/footer1.xml']);
    assert.equal(out.map.get('word/styles.xml').equals(tpl.map.get('word/styles.xml')), true);
    assert.equal(out.map.get('word/settings.xml').equals(tpl.map.get('word/settings.xml')), true);
    assert.equal(out.map.get('word/media/image1.png').equals(tpl.map.get('word/media/image1.png')), true);
    assert.equal(out.map.get('word/media/image2.png').equals(tpl.map.get('word/media/image2.png')), true);
    const doc = out.map.get('word/document.xml').toString('utf8');
    assert.doesNotMatch(doc, /\$\{[^}]+\}/);
    assert.match(doc, /<w:pgBorders\b/, 'page border kept');
    assert.equal((doc.match(/<w:drawing>/g) || []).length, 2, 'logo and seal kept');
    assert.equal((doc.match(/<w:tblBorders>/g) || []).length, 1, 'borderless layout table kept');
    // placeholder runs keep their formatting (red bold name, red bold award)
    assert.match(doc, /<w:b\/><w:color w:val="B31B1E"\/><w:sz w:val="32"\/><\/w:rPr><w:t xml:space="preserve">张伟<\/w:t>/);
    assert.match(doc, /<w:b\/><w:color w:val="B31B1E"\/><w:sz w:val="48"\/><w:spacing w:val="60"\/><\/w:rPr><w:t xml:space="preserve">一等奖<\/w:t>/);
    // structure ignoring text nodes is identical
    const strip = (xml) => xml.replace(/(<w:t\b[^>]*>)[\s\S]*?(<\/w:t>)/g, '$1$2').replace(/<w:t>/g, '<w:t xml:space="preserve">');
    assert.equal(strip(doc), strip(tpl.map.get('word/document.xml').toString('utf8')));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: table-cell placeholders are fields, not row loops', async () => {
  const dir = tmp();
  try {
    const res = await renderEach(CERT_TEMPLATE, [RECORDS[0]], { outDir: dir, manifest: false });
    const doc = await readZipEntryText(res.files[0].file, 'word/document.xml');
    const tplDoc = await readZipEntryText(CERT_TEMPLATE, 'word/document.xml');
    assert.equal((doc.match(/<w:tr\b/g) || []).length, (tplDoc.match(/<w:tr\b/g) || []).length, 'layout table still has all rows');
    assert.match(doc, /指导老师：李娜/);
    assert.match(doc, /颁发日期：2026年12月20日/);
    assert.match(doc, /颁发单位：某某教育基金会/);
    assert.equal(res.files[0].name, 'document-0001.docx');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: missing fields blank by default; strict throws and removes what it wrote', async () => {
  const dir = tmp();
  try {
    const partial = [{ ...RECORDS[0], teacher: undefined }, { ...RECORDS[1] }];
    const res = await renderEach(CERT_TEMPLATE, partial, { outDir: join(dir, 'blank'), name: 'c-${index}.docx' });
    assert.equal(res.count, 2);
    const text = await textOf(res.files[0].file);
    assert.match(text, /指导老师：\s*\n/);
    assert.doesNotMatch(text, /\$\{|undefined/);
    assert.equal(res.files[0].values.teacher, '');

    const strictDir = join(dir, 'strict');
    await assert.rejects(
      () => renderEach(CERT_TEMPLATE, partial, { outDir: strictDir, name: 'c-${index}.docx', strict: true }),
      (err) => {
        assert.equal(err.code, 'ERR_TEMPLATE_MISSING_FIELD');
        assert.equal(err.recordIndex, 0);
        assert.equal(err.field, 'teacher');
        assert.match(err.message, /record 1 \(c-0001\.docx\) has no value for field "teacher"/);
        return true;
      },
    );
    assert.deepEqual(existsSync(strictDir) ? readdirSync(strictDir) : [], [], 'no partial documents or manifest left behind');

    // failing later does not leave earlier outputs either
    const strictLate = join(dir, 'strict-late');
    await assert.rejects(
      () => renderEach(CERT_TEMPLATE, [RECORDS[0], { ...RECORDS[1], award: null }], { outDir: strictLate, name: 'c-${index}.docx', strict: true }),
      (err) => err.code === 'ERR_TEMPLATE_MISSING_FIELD' && err.recordIndex === 1,
    );
    assert.deepEqual(readdirSync(strictLate), []);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: skipErrors keeps good records and reports failures', async () => {
  const dir = tmp();
  try {
    const records = [RECORDS[0], { ...RECORDS[1], award: undefined }, RECORDS[2]];
    const res = await renderEach(CERT_TEMPLATE, records, {
      outDir: dir,
      name: 'c-${index}.docx',
      strict: true,
      skipErrors: true,
    });
    assert.equal(res.count, 2);
    assert.deepEqual(res.files.map((f) => f.name), ['c-0001.docx', 'c-0003.docx']);
    assert.equal(res.errors.length, 1);
    assert.equal(res.errors[0].index, 2);
    assert.equal(res.errors[0].error.code, 'ERR_TEMPLATE_MISSING_FIELD');
    assert.equal(existsSync(join(dir, 'c-0002.docx')), false);
    const manifest = JSON.parse(readFileSync(res.manifest, 'utf8'));
    assert.equal(manifest.documents, 2);
    assert.equal(manifest.errors.length, 1);
    assert.equal(manifest.errors[0].index, 2);
    assert.deepEqual(manifest.files.map((f) => f.index), [1, 3]);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: file names are sanitised, de-duplicated, and stay inside outDir', async () => {
  const dir = tmp();
  try {
    const outDir = join(dir, 'out');
    const records = [
      { ...RECORDS[0], name: '张/三:*?"<>|\\' },
      { ...RECORDS[1], name: '同名' },
      { ...RECORDS[2], name: '同名' },
      { ...RECORDS[0], name: '../../evil' },
      { ...RECORDS[1], name: '..hidden' },
      { ...RECORDS[2], name: '' },
    ];
    const res = await renderEach(CERT_TEMPLATE, records, { outDir, name: '证 ${name}' });
    const names = res.files.map((f) => f.name);
    for (const name of names) {
      assert.doesNotMatch(name, /[\\/:*?"<>|]/, `illegal character in ${name}`);
      assert.equal(name.includes('..'), false, `dot-dot in ${name}`);
      assert.equal(name.endsWith('.docx'), true);
      assert.equal(dirname(res.files.find((f) => f.name === name).file), outDir);
    }
    assert.equal(names[0], '证 张_三________.docx');
    assert.equal(names[1], '证 同名.docx');
    assert.equal(names[2], '证 同名-2.docx');
    assert.equal(names[3], '证 ._._evil.docx');
    assert.equal(names[4], '证 .hidden.docx');
    assert.equal(names[5], '证.docx');
    assert.equal(new Set(names.map((n) => n.toLowerCase())).size, names.length);

    // default pattern, padded ordinal
    const def = await renderEach(CERT_TEMPLATE, [RECORDS[0], RECORDS[1]], { outDir: join(dir, 'def'), manifest: false });
    assert.deepEqual(def.files.map((f) => f.name), ['document-0001.docx', 'document-0002.docx']);

    // ${index} in a pattern is 1-based and zero-padded; a record field named index wins
    const idx = await renderEach(CERT_TEMPLATE, [RECORDS[0], { ...RECORDS[1], index: 'X' }], {
      outDir: join(dir, 'idx'),
      name: 'n-${index}.docx',
      manifest: false,
    });
    assert.deepEqual(idx.files.map((f) => f.name), ['n-0001.docx', 'n-X.docx']);

    // function name
    const fn = await renderEach(CERT_TEMPLATE, RECORDS, {
      outDir: join(dir, 'fn'),
      name: (record, i) => `F-${i}-${record.cert_no}.docx`,
      manifest: false,
    });
    assert.deepEqual(fn.files.map((f) => f.name), ['F-0-A2026-0001.docx', 'F-1-A2026-0002.docx', 'F-2-A2026-0003.docx']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: overwrite protection, vars fallback, arrays+columns, async iterables, dotted paths', async () => {
  const dir = tmp();
  try {
    // overwrite:false refuses and leaves the existing file untouched
    const protect = join(dir, 'protect');
    await renderEach(CERT_TEMPLATE, [RECORDS[0]], { outDir: protect, name: 'c-${index}.docx', manifest: false });
    const target = join(protect, 'c-0001.docx');
    const firstBytes = readFileSync(target);
    const changed = { ...RECORDS[0], name: '另一个人' };
    await assert.rejects(
      () => renderEach(CERT_TEMPLATE, [changed], { outDir: protect, name: 'c-${index}.docx', manifest: false, overwrite: false }),
      (err) => err.code === 'ERR_BATCH_EXISTS',
    );
    assert.equal(readFileSync(target).equals(firstBytes), true);
    // overwrite:true (default) replaces it
    await renderEach(CERT_TEMPLATE, [changed], { outDir: protect, name: 'c-${index}.docx', manifest: false });
    assert.match(await textOf(target), /另一个人/);

    // global vars fall back for missing record fields
    const vars = { issuer: '某某教育基金会' };
    const noIssuer = RECORDS.map(({ issuer, ...rest }) => rest);
    const vres = await renderEach(CERT_TEMPLATE, noIssuer, { outDir: join(dir, 'vars'), vars, manifest: false });
    assert.match(await textOf(vres.files[0].file), /颁发单位：某某教育基金会/);

    // array records need columns
    const columns = ['cert_no', 'name', 'competition', 'award', 'teacher', 'date', 'issuer'];
    const arrays = RECORDS.map((r) => columns.map((c) => r[c]));
    const ares = await renderEach(CERT_TEMPLATE, arrays, { outDir: join(dir, 'arrays'), columns, name: '${cert_no}.docx', manifest: false });
    assert.match(await textOf(ares.files[0].file), /兹有 张伟 同学/);
    // arrays without columns cannot resolve named fields: blanks by default, strict throws
    const bare = await renderEach(CERT_TEMPLATE, arrays, { outDir: join(dir, 'arrays2'), manifest: false });
    assert.equal(bare.count, 3);
    assert.doesNotMatch(await textOf(bare.files[0].file), /张伟/);
    await assert.rejects(
      () => renderEach(CERT_TEMPLATE, arrays, { outDir: join(dir, 'arrays3'), manifest: false, strict: true }),
      (err) => err.code === 'ERR_TEMPLATE_MISSING_FIELD',
    );

    // async iterable + dotted paths
    const dottedTpl = join(dir, 'dotted.docx');
    await writeTableDoc([['${user.name}', '${award}']], { out: dottedTpl, header: ['Name', 'Award'] });
    async function* gen() {
      for (let i = 0; i < 5; i++) yield { user: { name: `U${i}` }, award: `A${i}` };
    }
    const dres = await renderEach(dottedTpl, gen(), { outDir: join(dir, 'dotted'), name: 'u-${user.name}.docx', manifest: false });
    assert.equal(dres.count, 5);
    assert.match(await textOf(dres.files[4].file), /U4\tA4/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: empty dataset, templates without placeholders and unsupported templates', async () => {
  const dir = tmp();
  try {
    const empty = await renderEach(CERT_TEMPLATE, [], { outDir: join(dir, 'empty') });
    assert.equal(empty.count, 0);
    assert.equal(JSON.parse(readFileSync(empty.manifest, 'utf8')).documents, 0);

    const plain = join(dir, 'plain.docx');
    await writeTableDoc([['a', 'b']], { out: plain, header: ['A', 'B'] });
    await assert.rejects(() => renderEach(plain, [{}], { outDir: join(dir, 'plain') }), (err) => err.code === 'ERR_NO_TEMPLATE_FIELD');

    const fake = join(dir, 'fake.docx');
    writeFileSync(fake, 'this is not a word document');
    await assert.rejects(() => renderEach(fake, [{}], { outDir: join(dir, 'fake') }), (err) => err.code === 'ERR_UNSUPPORTED_FORMAT');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('CLI render-each: xlsx, --sheet, csv with --vars and jsonl', async () => {
  const dir = tmp();
  try {
    const xlsx = join(dir, 'winners.xlsx');
    writeWinnersXlsx(xlsx);

    const outXlsx = join(dir, 'out-xlsx');
    let r = runCli(['render-each', CERT_TEMPLATE, xlsx, '--out-dir', outXlsx, '--name', '证书-${cert_no}-${name}.docx']);
    assert.equal(r.status, 0, r.stderr);
    assert.match(r.stdout, /documents : 3/);
    assert.match(r.stdout, /fields {4}: name, competition, award, teacher, date, issuer, cert_no/);
    assert.equal(existsSync(join(outXlsx, '证书-A2026-0001-张伟.docx')), true);
    assert.match(await textOf(join(outXlsx, '证书-A2026-0002-王芳.docx')), /兹有 王芳 同学/);
    assert.equal(JSON.parse(readFileSync(join(outXlsx, 'manifest.json'), 'utf8')).documents, 3);

    // second sheet selection
    const multi = join(dir, 'multi.xlsx');
    buildXlsx(multi, {
      sheets: [
        { name: '汇总', rows: [row(1, [[0, cell('A1', 'name', { t: 'inlineStr', xml: '<is><t>name</t></is>' })]])] },
        {
          name: '获奖名单',
          rows: [
            row(1, [
              [0, cell('A1', 'cert_no', { t: 'inlineStr', xml: '<is><t>cert_no</t></is>' })],
              [1, cell('B1', 'name', { t: 'inlineStr', xml: '<is><t>name</t></is>' })],
            ]),
            row(2, [
              [0, cell('A2', 'S-1', { t: 'inlineStr', xml: '<is><t>S-1</t></is>' })],
              [1, cell('B2', '赵六', { t: 'inlineStr', xml: '<is><t>赵六</t></is>' })],
            ]),
          ],
        },
      ],
    });
    const outSheet = join(dir, 'out-sheet');
    r = runCli(['render-each', CERT_TEMPLATE, multi, '--out-dir', outSheet, '--sheet', '获奖名单', '--name', '证书-${name}.docx', '--vars', '{"issuer":"某某教育基金会"}']);
    assert.equal(r.status, 0, r.stderr);
    assert.match(r.stdout, /documents : 1/);
    assert.match(await textOf(join(outSheet, '证书-赵六.docx')), /颁发单位：某某教育基金会/);

    // csv without issuer column, supplied through --vars
    const csv = join(dir, 'winners.csv');
    writeFileSync(
      csv,
      'cert_no,name,competition,award,teacher,date\n' +
        'C-1,陈一,数学竞赛,一等奖,李娜,2026-12-20\n' +
        'C-2,陈二,数学竞赛,二等奖,陈明,2026-12-20\n',
    );
    const outCsv = join(dir, 'out-csv');
    r = runCli(['render-each', CERT_TEMPLATE, csv, '--out-dir', outCsv, '--name', '证书-${cert_no}-${name}.docx', '--vars', '{"issuer":"某某教育基金会"}']);
    assert.equal(r.status, 0, r.stderr);
    assert.match(r.stdout, /documents : 2/);
    assert.match(await textOf(join(outCsv, '证书-C-1-陈一.docx')), /颁发单位：某某教育基金会/);

    // jsonl objects
    const jsonl = join(dir, 'winners.jsonl');
    writeFileSync(
      jsonl,
      `${JSON.stringify({ cert_no: 'J-1', name: '林一', award: '金奖', issuer: '基金会' })}\n` +
        `${JSON.stringify({ cert_no: 'J-2', name: '林二', award: '银奖', issuer: '基金会' })}\n`,
    );
    const outJsonl = join(dir, 'out-jsonl');
    r = runCli(['render-each', CERT_TEMPLATE, jsonl, '--out-dir', outJsonl, '--name', '证书-${name}.docx']);
    assert.equal(r.status, 0, r.stderr);
    assert.match(r.stdout, /documents : 2/);
    assert.match(await textOf(join(outJsonl, '证书-林一.docx')), /金奖/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('CLI render-each: strict failure, --no-overwrite, --no-manifest and exit status', async () => {
  const dir = tmp();
  try {
    const xlsx = join(dir, 'winners.xlsx');
    writeWinnersXlsx(xlsx, [
      ['A-1', '张伟', '大赛', '一等奖', '李娜', '', '某某教育基金会'],
      ['A-2', '王芳', '大赛', '', '陈明', '', '某某教育基金会'],
    ]);

    const out = join(dir, 'out');
    let r = runCli(['render-each', CERT_TEMPLATE, xlsx, '--out-dir', out, '--name', 'c-${cert_no}.docx', '--strict']);
    assert.equal(r.status, 1);
    assert.match(r.stderr, /record 2 \(c-A-2\.docx\) has no value for field "award"/);
    assert.deepEqual(existsSync(out) ? readdirSync(out) : [], []);

    r = runCli(['render-each', CERT_TEMPLATE, xlsx, '--out-dir', out, '--name', 'c-${cert_no}.docx', '--strict', '--skip-errors', '--no-manifest']);
    assert.equal(r.status, 1, 'skipped failures still exit non-zero');
    assert.match(r.stdout, /documents : 1/);
    assert.match(r.stderr, /FAIL record 2/);
    assert.equal(existsSync(join(out, 'manifest.json')), false);
    assert.deepEqual(readdirSync(out), ['c-A-1.docx']);

    // --no-overwrite refuses to replace
    r = runCli(['render-each', CERT_TEMPLATE, xlsx, '--out-dir', out, '--name', 'c-${cert_no}.docx', '--skip-errors', '--no-manifest', '--no-overwrite']);
    assert.equal(r.status, 1);
    assert.match(r.stderr, /c-A-1\.docx already exists/);

    // xls-style input refusal message comes from the format check; --sheet on a csv is ignored
    const csv = join(dir, 'x.csv');
    writeFileSync(csv, 'cert_no,name\na,b\n');
    r = runCli(['render-each', CERT_TEMPLATE, csv, '--out-dir', join(dir, 'csv-out'), '--no-manifest']);
    assert.equal(r.status, 0, r.stderr);
    assert.match(r.stdout, /documents : 1/);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('CLI render: existing table-row template can read .xlsx input', async () => {
  const dir = tmp();
  try {
    const tpl = join(dir, 'table.docx');
    await writeTableDoc([['${name}', '${qty}']], { out: tpl, header: ['Name', 'Qty'], title: 'List' });
    const xlsx = join(dir, 'rows.xlsx');
    buildXlsx(xlsx, {
      sheets: [
        {
          name: 'Data',
          rows: [
            row(1, [
              [0, cell('A1', 'name', { t: 'inlineStr', xml: '<is><t>name</t></is>' })],
              [1, cell('B1', 'qty', { t: 'inlineStr', xml: '<is><t>qty</t></is>' })],
            ]),
            row(2, [
              [0, cell('A2', '甲', { t: 'inlineStr', xml: '<is><t>甲</t></is>' })],
              [1, cell('B2', 2)],
            ]),
            row(3, [
              [0, cell('A3', '乙', { t: 'inlineStr', xml: '<is><t>乙</t></is>' })],
              [1, cell('B3', 5)],
            ]),
          ],
        },
      ],
    });
    const out = join(dir, 'out.docx');
    const r = runCli(['render', tpl, xlsx, '--out', out]);
    assert.equal(r.status, 0, r.stderr);
    assert.match(r.stdout, /rows {6}: 2/);
    const rows = [];
    for await (const row of readRows(out)) rows.push(row.values);
    assert.deepEqual(rows[0], ['Name', 'Qty']);
    assert.deepEqual(rows[1], ['甲', '2']);
    assert.deepEqual(rows[2], ['乙', '5']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('renderEach: paragraphs helper sees rendered values and no leftover placeholders', async () => {
  const dir = tmp();
  try {
    const res = await renderEach(CERT_TEMPLATE, [RECORDS[2]], { outDir: dir, manifest: false });
    let count = 0;
    for await (const p of readParagraphs(res.files[0].file)) {
      assert.doesNotMatch(p.text, /\$\{/);
      count++;
    }
    assert.ok(count > 5);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { zipSync, strToU8 } from 'fflate';
import { detectFormat, readBlocks, readParagraphs, readRows, listTables } from '../src/index.js';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const FIXTURES = new URL('./fixtures/', import.meta.url).pathname;

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-realworld-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

async function collect(iterable) {
  const out = [];
  for await (const item of iterable) out.push(item);
  return out;
}

const defaults = (body) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
  `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`;

function writeFixture(dir, name, { body, document, styles, main = 'word/document.xml', rels, extra = {} } = {}) {
  const entries = {
    '_rels/.rels':
      '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${main}"/></Relationships>`,
    [main]: document ?? defaults(body ?? ''),
  };
  if (styles !== null) {
    entries['word/styles.xml'] =
      styles ??
      `<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
  }
  if (rels) entries[rels.name] = rels.xml;
  for (const [entry, content] of Object.entries(extra)) {
    if (content !== null && content !== undefined) entries[entry] = content;
  }
  const data = {};
  for (const [entry, content] of Object.entries(entries)) data[entry] = strToU8(content);
  const file = join(dir, name);
  writeFileSync(file, zipSync(data));
  return file;
}

test('real-world: python-docx fixture reads exactly what python-docx sees', async () => {
  const file = join(FIXTURES, 'python-docx.docx');
  assert.equal(detectFormat(file), 'docx');
  const blocks = await collect(readBlocks(file));
  assert.deepEqual(blocks, [
    { type: 'heading', level: 1, text: '季度销售报告', style: 'Heading1' },
    { type: 'paragraph', text: '普通段落，包含 English and 中文。', style: null },
    { type: 'heading', level: 2, text: '明细', style: 'Heading2' },
    { type: 'tableStart', tableIndex: 0, columns: 3 },
    { type: 'row', tableIndex: 0, rowNumber: 1, values: ['id', 'name', 'note'] },
    { type: 'row', tableIndex: 0, rowNumber: 2, values: ['1', '张三', 'a<b>&c'] },
    { type: 'row', tableIndex: 0, rowNumber: 3, values: ['2', '李四', ''] },
    { type: 'row', tableIndex: 0, rowNumber: 4, values: ['3', '王五', 'x'] },
    { type: 'row', tableIndex: 0, rowNumber: 5, values: ['multi', 'line one\nline two', 'tail'] },
    { type: 'tableEnd', tableIndex: 0, rows: 5 },
    { type: 'paragraph', text: '结尾段落', style: null },
  ]);
});

test('real-world: LibreOffice fixture (converted from HTML) reads headings, body text and table', async () => {
  const file = join(FIXTURES, 'libreoffice.docx');
  assert.equal(detectFormat(file), 'docx');
  const paragraphs = await collect(readParagraphs(file));
  assert.deepEqual(
    paragraphs.map((p) => [p.type, p.level ?? 0, p.text]),
    [
      ['heading', 1, 'LibreOffice 报告'],
      ['paragraph', 0, '第一段。'],
      ['heading', 2, '表格'],
      ['paragraph', 0, '末尾。'],
    ],
  );
  const rows = await collect(readRows(file));
  assert.deepEqual(rows.map((r) => r.values), [
    ['编号', '姓名', '备注'],
    ['1', '甲', 'ok'],
    ['2', '乙', 'a < b'],
  ]);
});

test('real-world: tokenizer is insensitive to chunk boundaries (1 byte chunks give the same result)', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'chunks.docx', {
      body:
        '<w:p><w:r><w:t>第一段 &amp; 实体</w:t></w:r></w:p>' +
        '<w:tbl><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid>' +
        '<w:tr><w:tc><w:p><w:r><w:t>a&lt;b</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>中文😀</w:t></w:r></w:p></w:tc></w:tr>' +
        '</w:tbl>' +
        '<w:p><w:r><w:t>after</w:t></w:r></w:p>',
    });
    const reference = await collect(readBlocks(file));
    for (const chunkSize of [1, 2, 3, 5, 7, 16, 1024]) {
      const events = await collect(readBlocks(file, { chunkSize }));
      assert.deepEqual(events, reference, `chunkSize ${chunkSize} changed the output`);
    }
    assert.deepEqual(reference, [
      { type: 'paragraph', text: '第一段 & 实体', style: null },
      { type: 'tableStart', tableIndex: 0, columns: 2 },
      { type: 'row', tableIndex: 0, rowNumber: 1, values: ['a<b', '中文😀'] },
      { type: 'tableEnd', tableIndex: 0, rows: 1 },
      { type: 'paragraph', text: 'after', style: null },
    ]);

    // the committed fixtures must survive tiny chunks as well
    for (const name of ['python-docx.docx', 'libreoffice.docx']) {
      const defaultEvents = await collect(readBlocks(join(FIXTURES, name)));
      for (const chunkSize of [1, 7, 333]) {
        const events = await collect(readBlocks(join(FIXTURES, name), { chunkSize }));
        assert.deepEqual(events, defaultEvents, `${name} chunkSize ${chunkSize}`);
      }
    }
  } finally {
    cleanup();
  }
});

test('real-world: localized heading style ids ("1", "标题 2") and outline levels map to heading levels', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const styles =
      `<w:styles xmlns:w="${W_NS}">` +
      '<w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="2"><w:name w:val="标题 2"/></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>' +
      '</w:styles>';
    const file = writeFixture(dir, 'zh.docx', {
      styles,
      body:
        '<w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>中文版一级标题</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:pStyle w:val="2"/></w:pPr><w:r><w:t>二级标题</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>无样式定义</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>大纲级别</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>标题样式不算标题</w:t></w:r></w:p>',
    });
    assert.deepEqual(await collect(readBlocks(file)), [
      { type: 'heading', level: 1, text: '中文版一级标题', style: '1' },
      { type: 'heading', level: 2, text: '二级标题', style: '2' },
      { type: 'heading', level: 3, text: '无样式定义', style: 'Heading3' },
      { type: 'heading', level: 2, text: '大纲级别', style: null },
      { type: 'paragraph', text: '标题样式不算标题', style: 'Title' },
    ]);
    // even without any styles.xml the conventional styleId still works
    const noStyles = writeFixture(dir, 'nostyles.docx', {
      styles: null,
      body: '<w:p><w:pPr><w:pStyle w:val="Heading4"/></w:pPr><w:r><w:t>H4</w:t></w:r></w:p>',
    });
    assert.deepEqual(await collect(readBlocks(noStyles)), [{ type: 'heading', level: 4, text: 'H4', style: 'Heading4' }]);
  } finally {
    cleanup();
  }
});

test('real-world: CDATA sections, entities and xml:space are decoded correctly', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'cdata.docx', {
      body:
        '<w:p><w:r><w:t xml:space="preserve">  <![CDATA[a < b & c]]> tail  </w:t></w:r></w:p>' +
        '<w:p><w:r><w:t><![CDATA[&amp; stays literal]]></w:t></w:r></w:p>' +
        '<w:p><w:r><w:t>AT&amp;T &lt;tag&gt; &#x4e2d;&#25991; &quot;q&quot;</w:t></w:r></w:p>',
    });
    assert.deepEqual(
      (await collect(readParagraphs(file))).map((p) => p.text),
      ['  a < b & c tail  ', '&amp; stays literal', 'AT&T <tag> 中文 "q"'],
    );
  } finally {
    cleanup();
  }
});

test('real-world: tracked changes use insertions, drop deletions, and skip field codes', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'revisions.docx', {
      body:
        '<w:p>' +
        '<w:r><w:t>保留</w:t></w:r>' +
        '<w:del w:id="1" w:author="x"><w:r><w:delText>删除的字</w:delText></w:r></w:del>' +
        '<w:ins w:id="2" w:author="x"><w:r><w:t>插入的字</w:t></w:r></w:ins>' +
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
        '<w:r><w:t>7</w:t></w:r>' +
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
        '</w:p>',
    });
    assert.deepEqual(await collect(readParagraphs(file)), [{ type: 'paragraph', text: '保留插入的字7', style: null }]);
  } finally {
    cleanup();
  }
});

test('real-world: phonetic guide (w:ruby) keeps the base text and drops the annotation', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'ruby.docx', {
      body:
        '<w:p><w:r><w:ruby><w:rubyPr><w:hps w:val="11"/></w:rubyPr>' +
        '<w:rt><w:r><w:t>とうきょう</w:t></w:r></w:rt>' +
        '<w:rubyBase><w:r><w:t>東京</w:t></w:r></w:rubyBase></w:ruby></w:r></w:p>',
    });
    assert.deepEqual(await collect(readParagraphs(file)), [{ type: 'paragraph', text: '東京', style: null }]);
  } finally {
    cleanup();
  }
});

test('real-world: fldSimple results are kept while field instructions stay hidden', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'fldsimple.docx', {
      body:
        '<w:p><w:fldSimple w:instr=" MERGEFIELD Telefon "><w:r><w:t>«Telefon»</w:t></w:r></w:fldSimple></w:p>',
    });
    assert.deepEqual(await collect(readParagraphs(file)), [{ type: 'paragraph', text: '«Telefon»', style: null }]);
  } finally {
    cleanup();
  }
});

test('real-world: text boxes, mc:AlternateContent fallbacks and nested tables do not duplicate or leak content', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'boxes.docx', {
      body:
        '<w:p><w:r><w:t>正文</w:t></w:r><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>' +
        '<w:txbxContent><w:p><w:r><w:t>文本框</w:t></w:r></w:p></w:txbxContent>' +
        '</v:textbox></v:shape></w:pict></w:r></w:p>' +
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        '<mc:Choice Requires="wps"><w:p><w:r><w:t>备选1</w:t></w:r></w:p></mc:Choice>' +
        '<mc:Fallback><w:p><w:r><w:t>备选2</w:t></w:r></w:p></mc:Fallback>' +
        '</mc:AlternateContent>' +
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
        '<w:tr>' +
        '<w:tc><w:p><w:r><w:t>外层A1</w:t></w:r></w:p><w:p><w:r><w:t>第二段</w:t></w:r></w:p></w:tc>' +
        '<w:tc><w:p><w:r><w:t>外层B1</w:t></w:r></w:p>' +
        '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>内嵌</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        '<w:p><w:r><w:t>外层B后</w:t></w:r></w:p></w:tc>' +
        '</w:tr></w:tbl>',
    });
    assert.deepEqual(await collect(readBlocks(file)), [
      { type: 'paragraph', text: '正文', style: null },
      { type: 'tableStart', tableIndex: 0, columns: 2 },
      { type: 'row', tableIndex: 0, rowNumber: 1, values: ['外层A1\n第二段', '外层B1内嵌\n外层B后'] },
      { type: 'tableEnd', tableIndex: 0, rows: 1 },
    ]);
    assert.deepEqual(await listTables(file), [{ index: 0, rows: 1, columns: 2 }]);
  } finally {
    cleanup();
  }
});

test('real-world: tabs, breaks, page breaks, hyperlinks and content controls', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'breaks.docx', {
      body:
        '<w:p><w:r><w:t>before</w:t><w:tab/><w:t>after</w:t><w:br/><w:t>line2</w:t><w:cr/><w:t>line3</w:t></w:r></w:p>' +
        '<w:p><w:bookmarkStart w:id="0" w:name="b"/><w:r><w:t>点击</w:t></w:r>' +
        '<w:hyperlink r:id="rId9"><w:r><w:t>这里</w:t></w:r></w:hyperlink><w:bookmarkEnd w:id="0"/></w:p>' +
        '<w:sdt><w:sdtContent><w:p><w:r><w:t>控件内</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
        '<w:p><w:r><w:t>page1</w:t></w:r></w:p>' +
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
        '<w:p><w:r><w:t>page2</w:t></w:r></w:p>',
    });
    assert.deepEqual(await collect(readBlocks(file)), [
      { type: 'paragraph', text: 'before\tafter\nline2\nline3', style: null },
      { type: 'paragraph', text: '点击这里', style: null },
      { type: 'paragraph', text: '控件内', style: null },
      { type: 'paragraph', text: 'page1', style: null },
      { type: 'pagebreak' },
      { type: 'paragraph', text: 'page2', style: null },
    ]);
  } finally {
    cleanup();
  }
});

test('real-world: non-standard main part and styles paths are resolved through the package rels', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const main = 'word/document2.xml';
    const file = writeFixture(dir, 'custom.docx', {
      main,
      document:
        `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body>` +
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>自定义路径</w:t></w:r></w:p>' +
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        '<w:sectPr/></w:body></w:document>',
      styles: null,
      extra: {
        'word/myStyles.xml':
          `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`,
        'word/_rels/document2.xml.rels':
          '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="myStyles.xml"/></Relationships>',
      },
    });
    assert.equal(detectFormat(file), 'docx');
    assert.deepEqual(await collect(readBlocks(file)), [
      { type: 'heading', level: 1, text: '自定义路径', style: 'Heading1' },
      { type: 'tableStart', tableIndex: 0, columns: 0 },
      { type: 'row', tableIndex: 0, rowNumber: 1, values: ['cell'] },
      { type: 'tableEnd', tableIndex: 0, rows: 1 },
    ]);
    assert.deepEqual(await listTables(file), [{ index: 0, rows: 1, columns: 1 }]);
  } finally {
    cleanup();
  }
});

test('real-world: .docm macro documents are read like .docx', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'macro.docm', {
      body: '<w:p><w:r><w:t>macro doc</w:t></w:r></w:p>',
      extra: { 'word/vbaProject.bin': 'not really a macro' },
    });
    assert.equal(detectFormat(file), 'docm');
    assert.deepEqual(await collect(readParagraphs(file)), [{ type: 'paragraph', text: 'macro doc', style: null }]);
    assert.deepEqual(await collect(readRows(file)), []);
  } finally {
    cleanup();
  }
});

test('real-world: empty document body yields no blocks', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'empty-body.docx', { body: '<w:sectPr/>' });
    assert.deepEqual(await collect(readBlocks(file)), []);
  } finally {
    cleanup();
  }
});

test('real-world: a docx with a plain <w:t> split across every single byte still decodes', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = writeFixture(dir, 'long.docx', {
      body: `<w:p><w:r><w:t>${'数据🙂&amp;'.repeat(2000)}</w:t></w:r></w:p>`,
    });
    const events = await collect(readBlocks(file, { chunkSize: 1 }));
    assert.equal(events.length, 1);
    assert.equal(events[0].text, '数据🙂&'.repeat(2000));
    // Buffer input is accepted too
    const fromBuffer = await collect(readBlocks(readFileSync(file)));
    assert.deepEqual(fromBuffer, events);
  } finally {
    cleanup();
  }
});

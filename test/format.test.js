import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { zipSync, strToU8 } from 'fflate';
import { detectFormat, readBlocks, writeTableDoc } from '../src/index.js';

function tempDir() {
  const dir = mkdtempSync(join(tmpdir(), 'wordfold-format-'));
  return { dir, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

function zipFile(dir, name, entries) {
  const data = {};
  for (const [entry, content] of Object.entries(entries)) data[entry] = strToU8(content);
  const file = join(dir, name);
  writeFileSync(file, zipSync(data));
  return file;
}

const ROOT_RELS = (target) =>
  '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/></Relationships>`;

test('detectFormat: identifies real container formats regardless of extension', () => {
  const { dir, cleanup } = tempDir();
  try {
    const docx = zipFile(dir, 'really-docx.bin', {
      '_rels/.rels': ROOT_RELS('word/document.xml'),
      'word/document.xml': '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>',
    });
    assert.equal(detectFormat(docx), 'docx');

    const docm = zipFile(dir, 'macro.docx', {
      '_rels/.rels': ROOT_RELS('word/document.xml'),
      'word/document.xml': '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
      'word/vbaProject.bin': 'binary',
    });
    assert.equal(detectFormat(docm), 'docm');

    // non-standard main part path, only findable through _rels/.rels
    const custom = zipFile(dir, 'custom.docx', {
      '_rels/.rels': ROOT_RELS('/word/document2.xml'),
      'word/document2.xml': '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>',
    });
    assert.equal(detectFormat(custom), 'docx');

    const odt = zipFile(dir, 'mislabelled.docx', {
      mimetype: 'application/vnd.oasis.opendocument.text',
      'content.xml': '<office:document-content/>',
      'styles.xml': '<office:document-styles/>',
    });
    assert.equal(detectFormat(odt), 'odt');

    const ods = zipFile(dir, 'sheet.zip', {
      mimetype: 'application/vnd.oasis.opendocument.spreadsheet',
      'content.xml': '<office:document-content/>',
    });
    assert.equal(detectFormat(ods), 'ods');

    const xlsx = zipFile(dir, 'sheet.docx', { 'xl/workbook.xml': '<workbook/>' });
    assert.equal(detectFormat(xlsx), 'xlsx');

    const pptx = zipFile(dir, 'deck.docx', { 'ppt/presentation.xml': '<presentation/>' });
    assert.equal(detectFormat(pptx), 'pptx');

    const plainZip = zipFile(dir, 'archive.docx', { 'readme.txt': 'hi' });
    assert.equal(detectFormat(plainZip), 'zip');

    const rtf = join(dir, 'old.doc');
    writeFileSync(rtf, '{\\rtf1\\ansi hello}');
    assert.equal(detectFormat(rtf), 'rtf');

    const html = join(dir, 'table.xls');
    writeFileSync(html, '<!DOCTYPE html><html><body><table><tr><td>x</td></tr></table></body></html>');
    assert.equal(detectFormat(html), 'html');

    const wordml = join(dir, 'wordml.xml');
    writeFileSync(wordml, '<?xml version="1.0"?><w:wordDocument xmlns:w="urn:schemas-microsoft-com:office:word"><w:body/></w:wordDocument>');
    assert.equal(detectFormat(wordml), 'wordml');

    const ole = join(dir, 'legacy.doc');
    const oleHeader = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    const needle = Buffer.from('W\0o\0r\0d\0D\0o\0c\0u\0m\0e\0n\0t\0', 'latin1');
    writeFileSync(ole, Buffer.concat([oleHeader, Buffer.alloc(64), needle, Buffer.alloc(64)]));
    assert.equal(detectFormat(ole), 'doc');

    const empty = join(dir, 'empty.docx');
    writeFileSync(empty, '');
    assert.equal(detectFormat(empty), 'empty');

    const binary = join(dir, 'blob.docx');
    writeFileSync(binary, Buffer.from([0x00, 0x01, 0x02, 0x00, 0x03]));
    assert.equal(detectFormat(binary), 'binary');

    const text = join(dir, 'notes.docx');
    writeFileSync(text, 'just some plain text');
    assert.equal(detectFormat(text), 'text');
  } finally {
    cleanup();
  }
});

test('unsupported inputs fail with an actionable message and code', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const rtf = join(dir, 'old.doc');
    writeFileSync(rtf, '{\\rtf1\\ansi hello}');
    await assert.rejects(async () => {
      for await (const _event of readBlocks(rtf)) {
        /* consume */
      }
    }, (err) => {
      assert.equal(err.code, 'ERR_UNSUPPORTED_FORMAT');
      assert.equal(err.format, 'rtf');
      assert.match(err.message, /RTF/);
      assert.match(err.message, /convert-to docx/);
      return true;
    });

    const ole = join(dir, 'legacy.doc');
    const oleHeader = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    writeFileSync(ole, Buffer.concat([oleHeader, Buffer.alloc(16), Buffer.from('W\0o\0r\0d\0D\0o\0c\0u\0m\0e\0n\0t\0', 'latin1')]));
    await assert.rejects(async () => {
      for await (const _event of readBlocks(ole)) {
        /* consume */
      }
    }, (err) => {
      assert.equal(err.code, 'ERR_UNSUPPORTED_FORMAT');
      assert.equal(err.format, 'doc');
      assert.match(err.message, /legacy Word 97-2003/);
      return true;
    });

    const xlsx = zipFile(dir, 'book.docx', { 'xl/workbook.xml': '<workbook/>' });
    await assert.rejects(async () => {
      for await (const _event of readBlocks(xlsx)) {
        /* consume */
      }
    }, (err) => {
      assert.equal(err.format, 'xlsx');
      assert.match(err.message, /spreadsheet/);
      return true;
    });

    const odt = zipFile(dir, 'text.docx', {
      mimetype: 'application/vnd.oasis.opendocument.text',
      'content.xml': '<office:document-content/>',
    });
    await assert.rejects(async () => {
      for await (const _event of readBlocks(odt)) {
        /* consume */
      }
    }, (err) => {
      assert.equal(err.format, 'odt');
      assert.match(err.message, /--convert-to docx/);
      return true;
    });

    await assert.rejects(async () => {
      for await (const _event of readBlocks(join(dir, 'does-not-exist.docx'))) {
        /* consume */
      }
    }, /ENOENT/);
  } finally {
    cleanup();
  }
});

test('detectFormat accepts files written by wordfold', async () => {
  const { dir, cleanup } = tempDir();
  try {
    const file = join(dir, 'out.docx');
    await writeTableDoc([[1, 2]], { out: file });
    assert.equal(detectFormat(file), 'docx');
  } finally {
    cleanup();
  }
});

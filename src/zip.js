// Streaming zip reading and writing on top of fflate.
// Reading: one pass over the file, an entry handler is invoked synchronously per chunk so the
// caller can process data without buffering the whole entry.
// Writing: entries are deflated and handed to a sink (fd) chunk by chunk, so memory stays flat.

import { createReadStream, openSync, readSync, writeSync, closeSync } from 'node:fs';
import { createHash } from 'node:crypto';
import * as zlib from 'node:zlib';
import { Deflate, Unzip, UnzipInflate } from 'fflate';

/**
 * Scan a zip file once. `onEntry(name, chunk, final)` is called for every entry that the
 * `only` filter accepts; chunks are Uint8Array slices. Returns a plain map of collected
 * small entries when `collect` is provided.
 *
 * @param {string} filePath
 * @param {(name: string, chunk: Uint8Array, final: boolean) => void} onEntry
 * @param {{ only?: (name: string) => boolean, beforeChunk?: () => Promise<void> | void }} [options]
 */
export async function scanZip(filePath, onEntry, options = {}) {
  const { only = () => true, beforeChunk, chunkSize = 1 << 15 } = options;
  const unzip = new Unzip();
  unzip.register(UnzipInflate);

  let failure = null;

  unzip.onfile = (file) => {
    const wanted = only(file.name) !== false;
    file.ondata = (err, chunk, final) => {
      if (err) {
        failure = err;
        return;
      }
      if (!wanted) return;
      onEntry(file.name, chunk, final);
    };
    file.start();
  };

  const stream = createReadStream(filePath, { highWaterMark: chunkSize });
  try {
    for await (const buf of stream) {
      unzip.push(buf, false);
      if (failure) throw failure;
      if (beforeChunk) await beforeChunk();
    }
  } finally {
    stream.destroy();
  }
  unzip.push(new Uint8Array(0), true);
  if (failure) throw failure;
}

const textDecoder = new TextDecoder();

/** Read a single small entry (e.g. workbook.xml) into a string. */
export async function readZipEntryText(filePath, entryName) {
  let text = '';
  await scanZip(
    filePath,
    (_name, chunk, final) => {
      if (chunk && chunk.length) text += textDecoder.decode(chunk, { stream: !final });
    },
    { only: (name) => name === entryName },
  );
  return text;
}

const CRC_TABLE = new Uint32Array(256);
for (let n = 0; n < 256; n++) {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  CRC_TABLE[n] = c >>> 0;
}

const nativeCrc32 = typeof zlib.crc32 === 'function' ? zlib.crc32 : null;

function crc32Update(crc, data) {
  if (nativeCrc32) return nativeCrc32(data, crc) >>> 0;
  let c = (crc ^ 0xffffffff) >>> 0;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** CRC-32 of a whole buffer (used when pre-compressing entries for many outputs). */
export function crc32(data) {
  return crc32Update(0, data);
}

function dosDateTime(d) {
  const year = Math.max(1980, d.getFullYear());
  const time = ((d.getHours() & 0x1f) << 11) | ((d.getMinutes() & 0x3f) << 5) | ((d.getSeconds() >> 1) & 0x1f);
  const date = (((year - 1980) & 0x7f) << 9) | (((d.getMonth() + 1) & 0xf) << 5) | (d.getDate() & 0x1f);
  return { time, date };
}

/**
 * Streaming zip writer with plain (non-data-descriptor) entries.
 *
 * Entries are deflated chunk by chunk into the file; the local header is written first with
 * zeroed CRC/sizes and patched in place once the entry ends, so every reader sees a standard
 * zip entry (no bit-3 data descriptor). fflate's Zip/ZipDeflate always emit data descriptors,
 * which LibreOffice and Excel reject for xlsx; hence this small writer.
 *
 * Entries must be written one at a time, in order. 32-bit zip only (parts < 4 GB).
 */
export class ZipWriter {
  constructor(filePath, { compress = true, level = 1, mtime = new Date() } = {}) {
    this.filePath = filePath;
    this.fd = openSync(filePath, 'w');
    this.compress = compress;
    this.level = Math.max(0, Math.min(9, level));
    this.bytes = 0;
    this.entries = [];
    this.active = null;
    this.closed = false;
    this.result = null;
    const { time, date } = dosDateTime(mtime);
    this.time = time;
    this.date = date;
  }

  #write(buf) {
    if (buf && buf.length) {
      writeSync(this.fd, buf);
      this.bytes += buf.length;
    }
  }

  /** Start a new entry; returns a `push(chunkStringOrBytes, final)` function. */
  beginEntry(name) {
    if (this.active) throw new Error(`entry "${this.active.entry.name}" is still open`);
    if (this.closed) throw new Error('zip writer is closed');
    const nameBytes = Buffer.from(name, 'utf8');
    const flags = /[^\x00-\x7f]/.test(name) ? 0x0800 : 0;
    const method = this.compress ? 8 : 0;
    const offset = this.bytes;
    const header = Buffer.alloc(30);
    header.writeUInt32LE(0x04034b50, 0);
    header.writeUInt16LE(20, 4); // version needed
    header.writeUInt16LE(flags, 6);
    header.writeUInt16LE(method, 8);
    header.writeUInt16LE(this.time, 10);
    header.writeUInt16LE(this.date, 12);
    header.writeUInt32LE(0, 14); // crc32 patched at entry end
    header.writeUInt32LE(0, 18); // compressed size patched at entry end
    header.writeUInt32LE(0, 22); // uncompressed size patched at entry end
    header.writeUInt16LE(nameBytes.length, 26);
    header.writeUInt16LE(0, 28);
    this.#write(header);
    this.#write(nameBytes);

    const entry = { name, nameBytes, flags, method, offset, crc: 0, csize: 0, usize: 0, time: this.time, date: this.date };
    let deflate = null;
    if (this.compress) {
      deflate = new Deflate({ level: this.level });
      deflate.ondata = (chunk) => {
        if (chunk && chunk.length) {
          this.#write(Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength));
          entry.csize += chunk.length;
        }
      };
    }
    this.active = { entry, deflate };

    const self = this;
    return function push(data, final = false) {
      if (self.closed) throw new Error('zip writer is closed');
      if (!self.active || self.active.entry !== entry) throw new Error(`entry "${name}" is not open`);
      const bytes = typeof data === 'string' ? Buffer.from(data, 'utf8') : (data || new Uint8Array(0));
      if (bytes.length) {
        entry.usize += bytes.length;
        entry.crc = crc32Update(entry.crc, bytes);
        if (deflate) deflate.push(bytes, final && true);
        else {
          self.#write(Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength));
          entry.csize += bytes.length;
        }
      } else if (deflate && final) {
        deflate.push(new Uint8Array(0), true);
      }
      if (final) self.#finishEntry(entry);
    };
  }

  #finishEntry(entry) {
    if (entry.csize > 0xffffffff || entry.usize > 0xffffffff || entry.offset > 0xffffffff) {
      throw new Error('wordfold: a zip entry exceeded the 4 GB zip limit (zip64 is not supported)');
    }
    const patch = Buffer.alloc(12);
    patch.writeUInt32LE(entry.crc >>> 0, 0);
    patch.writeUInt32LE(entry.csize >>> 0, 4);
    patch.writeUInt32LE(entry.usize >>> 0, 8);
    writeSync(this.fd, patch, 0, 12, entry.offset + 14);
    this.entries.push(entry);
    this.active = null;
  }

  /** Convenience: write a whole small entry in one go. */
  writeText(name, text) {
    const push = this.beginEntry(name);
    push(text, true);
  }

  /**
   * Write one entry from bytes that are already compressed (method 8) or stored (method 0).
   * No deflate object is allocated; used when the same entry is copied into many archives.
   *
   * @param {string} name
   * @param {{ data: Uint8Array, method?: number, crc: number, csize?: number, usize?: number }} raw
   */
  writeRaw(name, raw) {
    if (this.active) throw new Error(`entry "${this.active.entry.name}" is still open`);
    if (this.closed) throw new Error('zip writer is closed');
    const data = Buffer.isBuffer(raw.data) ? raw.data : Buffer.from(raw.data);
    const method = raw.method ?? 8;
    const usize = raw.usize ?? data.length;
    const csize = raw.csize ?? data.length;
    const nameBytes = Buffer.from(name, 'utf8');
    const flags = /[^\x00-\x7f]/.test(name) ? 0x0800 : 0;
    const offset = this.bytes;
    if (csize > 0xffffffff || usize > 0xffffffff || offset > 0xffffffff) {
      throw new Error('wordfold: a zip entry exceeded the 4 GB zip limit (zip64 is not supported)');
    }
    const header = Buffer.alloc(30);
    header.writeUInt32LE(0x04034b50, 0);
    header.writeUInt16LE(20, 4);
    header.writeUInt16LE(flags, 6);
    header.writeUInt16LE(method, 8);
    header.writeUInt16LE(this.time, 10);
    header.writeUInt16LE(this.date, 12);
    header.writeUInt32LE(raw.crc >>> 0, 14);
    header.writeUInt32LE(csize >>> 0, 18);
    header.writeUInt32LE(usize >>> 0, 22);
    header.writeUInt16LE(nameBytes.length, 26);
    header.writeUInt16LE(0, 28);
    this.#write(header);
    this.#write(nameBytes);
    this.#write(data);
    this.entries.push({ name, nameBytes, flags, method, offset, crc: raw.crc >>> 0, csize, usize, time: this.time, date: this.date });
  }

  /** Finish the archive and close the file descriptor. */
  end() {
    if (this.closed) return this.summary();
    if (this.active) throw new Error(`entry "${this.active.entry.name}" is still open`);
    if (this.entries.length > 0xffff) throw new Error('wordfold: too many zip entries');
    const cdOffset = this.bytes;
    let cdSize = 0;
    for (const e of this.entries) {
      const buf = Buffer.alloc(46 + e.nameBytes.length);
      buf.writeUInt32LE(0x02014b50, 0);
      buf.writeUInt16LE((3 << 8) | 20, 4); // made by: Unix, 2.0
      buf.writeUInt16LE(20, 6);
      buf.writeUInt16LE(e.flags, 8);
      buf.writeUInt16LE(e.method, 10);
      buf.writeUInt16LE(e.time, 12);
      buf.writeUInt16LE(e.date, 14);
      buf.writeUInt32LE(e.crc >>> 0, 16);
      buf.writeUInt32LE(e.csize >>> 0, 20);
      buf.writeUInt32LE(e.usize >>> 0, 24);
      buf.writeUInt16LE(e.nameBytes.length, 28);
      buf.writeUInt16LE(0, 30);
      buf.writeUInt16LE(0, 32);
      buf.writeUInt16LE(0, 34);
      buf.writeUInt16LE(0, 36);
      buf.writeUInt32LE((0o100644 << 16) >>> 0, 38);
      buf.writeUInt32LE(e.offset >>> 0, 42);
      e.nameBytes.copy(buf, 46);
      this.#write(buf);
      cdSize += buf.length;
    }
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4);
    eocd.writeUInt16LE(0, 6);
    eocd.writeUInt16LE(this.entries.length, 8);
    eocd.writeUInt16LE(this.entries.length, 10);
    eocd.writeUInt32LE(cdSize, 12);
    eocd.writeUInt32LE(cdOffset, 16);
    eocd.writeUInt16LE(0, 20);
    this.#write(eocd);
    closeSync(this.fd);
    this.closed = true;
    this.result = { file: this.filePath, bytes: this.bytes, sha256: this.#hashFile() };
    return this.result;
  }

  #hashFile() {
    const hash = createHash('sha256');
    const fd = openSync(this.filePath, 'r');
    try {
      const buf = Buffer.allocUnsafe(1 << 20);
      let n;
      while ((n = readSync(fd, buf, 0, buf.length, null)) > 0) hash.update(buf.subarray(0, n));
    } finally {
      closeSync(fd);
    }
    return hash.digest('hex');
  }

  abort() {
    if (this.closed) return;
    try { closeSync(this.fd); } catch { /* ignore */ }
    this.closed = true;
    this.active = null;
  }

  summary() {
    return this.result || { file: this.filePath, bytes: this.bytes, sha256: null };
  }
}

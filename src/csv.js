// Streaming CSV parser (RFC 4180 style: quotes, doubled quotes, embedded newlines, CRLF).

async function* iterateText(source) {
  if (typeof source === 'string') {
    yield source;
    return;
  }
  if (Buffer.isBuffer(source) || source instanceof Uint8Array) {
    yield new TextDecoder().decode(source);
    return;
  }
  const decoder = new TextDecoder();
  for await (const chunk of source) {
    yield typeof chunk === 'string' ? chunk : decoder.decode(chunk, { stream: true });
  }
  const tail = decoder.decode();
  if (tail) yield tail;
}

/**
 * @param {string|Buffer|AsyncIterable<string|Buffer>} source
 * @param {{ delimiter?: string }} [options]
 * @returns {AsyncGenerator<Array<string>>}
 */
export async function* parseCsv(source, options = {}) {
  const delimiter = options.delimiter ?? ',';
  let field = '';
  let fields = [];
  let inQuotes = false;
  let any = false;
  let first = true;

  for await (let text of iterateText(source)) {
    if (first) {
      if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
      first = false;
    }
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') {
            field += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          field += ch;
        }
      } else if (ch === '"' && field === '') {
        inQuotes = true;
        any = true;
      } else if (ch === delimiter) {
        fields.push(field);
        field = '';
        any = true;
      } else if (ch === '\r') {
        // handled by the following \n
      } else if (ch === '\n') {
        if (any || field !== '' || fields.length > 0) {
          fields.push(field);
          yield fields;
        }
        fields = [];
        field = '';
        any = false;
      } else {
        field += ch;
        any = true;
      }
    }
  }
  if (any || field !== '' || fields.length > 0) {
    fields.push(field);
    yield fields;
  }
}

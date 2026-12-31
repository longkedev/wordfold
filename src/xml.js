// Minimal XML helpers shared by the reader and writer.

const NAMED_ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

export function decodeXml(input) {
  if (input.indexOf('&') === -1) return input;
  return input.replace(/&(#[xX][0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (match, body) => {
    if (body[0] === '#') {
      const code = body[1] === 'x' || body[1] === 'X'
        ? parseInt(body.slice(2), 16)
        : parseInt(body.slice(1), 10);
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match;
    }
    return NAMED_ENTITIES[body] ?? match;
  });
}

/**
 * Decode raw XML character data: entity references are decoded, `<![CDATA[...]]>`
 * wrappers are unwrapped (their payload is literal text and must not be decoded again).
 */
export function decodeText(raw) {
  if (raw.indexOf('<![CDATA[') === -1) return decodeXml(raw);
  let out = '';
  let pos = 0;
  while (true) {
    const start = raw.indexOf('<![CDATA[', pos);
    if (start === -1) return out + decodeXml(raw.slice(pos));
    out += decodeXml(raw.slice(pos, start));
    const end = raw.indexOf(']]>', start + 9);
    if (end === -1) return out + raw.slice(start + 9);
    out += raw.slice(start + 9, end);
    pos = end + 3;
  }
}

export function escapeXml(value) {
  return String(value)
    .replace(/[&<>]/g, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : '&gt;'))
    // control characters are illegal in XML 1.0
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

/**
 * Read an attribute out of a raw attribute string, e.g. `r="A1" t="s"`.
 */
export function getAttr(attrs, name) {
  const re = new RegExp(`(?:^|\\s)${name}="([^"]*)"`);
  const match = re.exec(attrs);
  return match ? decodeXml(match[1]) : undefined;
}

const A = 65;

export function columnName(index) {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(A + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function columnIndex(ref) {
  let n = 0;
  for (let i = 0; i < ref.length; i++) {
    const code = ref.charCodeAt(i);
    if (code < 65 || code > 90) break;
    n = n * 26 + (code - 64);
  }
  return n - 1;
}

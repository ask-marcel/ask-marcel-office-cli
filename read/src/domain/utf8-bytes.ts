// The converters read each text file as UTF-8. Excel and Notepad on Windows write Windows-1252 or UTF-16 as
// well: an accent came out as a replacement character, a UTF-16 table as letters with gaps, and a text or
// an XML file was refused. The bytes of such a file are turned into UTF-8 before a converter reads them.
// The sync tool (ask-marcel-office-sync, src/domain/utf8-bytes.ts) has the same rules for a file on the disk.

// The kinds that are text and nothing else.
const TEXT_KINDS: ReadonlySet<string> = new Set(['csv', 'htm', 'html', 'ics', 'json', 'log', 'md', 'sarif', 'txt', 'xml', 'yaml', 'yml']);

// The kinds that can name their character set inside the file.
const NAMING_KINDS: ReadonlySet<string> = new Set(['htm', 'html', 'xml']);

const decodedAs = (bytes: Uint8Array, charset: string, fatal: boolean): string | undefined => {
  try {
    return new TextDecoder(charset, { fatal }).decode(bytes);
  } catch {
    return undefined;
  }
};

// UTF-16 says its byte order in its first two bytes.
const markedUtf16 = (bytes: Uint8Array): string | undefined => {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return 'utf-16le';
  return bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : undefined;
};

// UTF-16 without that mark is clear when more than half of its characters are Latin letters: the high
// byte of each is zero, and no low byte is. Such bytes can pass for UTF-8 with zeros in it, so this is asked first.
const clearUtf16 = (bytes: Uint8Array): string | undefined => {
  const zeros = [0, 0];
  for (let at = 0; at < bytes.length; at += 1) {
    if (bytes[at] === 0) zeros[at % 2] = (zeros[at % 2] ?? 0) + 1;
  }
  const [first = 0, second = 0] = zeros;
  if (first === 0 && second * 4 > bytes.length) return decodedAs(bytes, 'utf-16le', true);
  return second === 0 && first * 4 > bytes.length ? decodedAs(bytes, 'utf-16be', true) : undefined;
};

// The name stands at the top of the file: `<?xml version="1.0" encoding="…"?>`, `<meta charset="…">` or
// `<meta http-equiv="Content-Type" content="text/html; charset=…">`.
const TOP_BYTES = 4096;
const XML_NAME = /^\s*<\?xml\s[^>]*\bencoding\s*=\s*["']([^"']+)["']/i;
const META_TAG = /<meta\s[^<>]*/gi;
const HTML_NAME = /\bcharset\s*=\s*["']?([\w.:-]+)/i;

// A name that was read byte by byte cannot be UTF-16, whatever it says: .NET writes `encoding="utf-16"` at the top
// of files that are not, and Outlook `charset=unicode`, another name of it. UTF-8 is no help either, for the bytes are
// not valid UTF-8 when it is asked.
const helps = (name: string): boolean => {
  try {
    return !new TextDecoder(name).encoding.startsWith('utf-');
  } catch {
    return false;
  }
};

const metaName = (top: string): string | undefined => {
  for (const [tag] of top.matchAll(META_TAG)) {
    const name = HTML_NAME.exec(tag)?.[1];
    if (name !== undefined) return name;
  }
  return undefined;
};

const namedText = (bytes: Uint8Array): string | undefined => {
  const top = new TextDecoder('windows-1252').decode(bytes.subarray(0, TOP_BYTES));
  const name = XML_NAME.exec(top)?.[1] ?? metaName(top);
  return name !== undefined && helps(name) ? new TextDecoder(name).decode(bytes) : undefined;
};

const REPLACEMENT = 0xfffd;

// One damaged or cut character does not make a UTF-8 file Windows-1252: read so, each good accent in it
// would become two wrong characters. It stays UTF-8 when it opens with the mark of UTF-8, while more of its
// characters are good than damaged, or when it has a good one and only its last one is cut.
const saysUtf8 = (bytes: Uint8Array): boolean => bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;

// A strict read that waits for more bytes takes a cut last character, and refuses each other damage.
const onlyCut = (bytes: Uint8Array): boolean => {
  try {
    new TextDecoder('utf-8', { fatal: true }).decode(bytes, { stream: true });
    return true;
  } catch {
    return false;
  }
};

const damagedUtf8 = (bytes: Uint8Array): string | undefined => {
  const text = new TextDecoder().decode(bytes);
  let good = 0;
  let damaged = 0;
  for (let at = 0; at < text.length; at += 1) {
    const code = text.charCodeAt(at);
    if (code === REPLACEMENT) damaged += 1;
    else if (code > 0x7f) good += 1;
  }
  return saysUtf8(bytes) || good > damaged || (good > 0 && onlyCut(bytes)) ? text : undefined;
};

// Windows-1252 has a character for each byte, so a program or a picture under the name of a text would
// become pages of signs. A zero, or more than one control character in twenty, is no text.
const CONTROLS_OF_TEXT: ReadonlySet<number> = new Set([0x09, 0x0a, 0x0b, 0x0c, 0x0d, 0x1a, 0x1b]);

const isText = (text: string): boolean => {
  let controls = 0;
  for (let at = 0; at < text.length; at += 1) {
    const code = text.charCodeAt(at);
    if (code === 0) return false;
    if (code < 0x20 && !CONTROLS_OF_TEXT.has(code)) controls += 1;
  }
  return controls * 20 <= text.length;
};

const otherText = (bytes: Uint8Array, kind: string): string => {
  const named = NAMING_KINDS.has(kind) ? namedText(bytes) : undefined;
  return named ?? damagedUtf8(bytes) ?? new TextDecoder('windows-1252').decode(bytes);
};

const foreignText = (bytes: Uint8Array, kind: string): string | undefined => {
  const marked = markedUtf16(bytes);
  if (marked !== undefined) return decodedAs(bytes, marked, false);
  const clear = clearUtf16(bytes);
  if (clear !== undefined) return clear;
  return decodedAs(bytes, 'utf-8', true) === undefined ? otherText(bytes, kind) : undefined;
};

// The bytes of a text file in UTF-8. Valid UTF-8, a file of any other kind, and bytes that are no text
// come back as they are.
export const utf8Bytes = (bytes: Uint8Array, extension: string): Uint8Array => {
  if (!TEXT_KINDS.has(extension)) return bytes;
  const text = foreignText(bytes, extension);
  return text === undefined || !isText(text) ? bytes : new TextEncoder().encode(text);
};

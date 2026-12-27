import { describe, expect, it } from 'bun:test';
import { utf8Bytes } from './utf8-bytes.ts';

// One character a byte, so a file in an 8-bit character set is written as its bytes: é is \u00E9.
const bytes = (text: string): Uint8Array => Uint8Array.from(text, (character) => character.charCodeAt(0));

const utf16 = (text: string, order: 'le' | 'be'): Uint8Array =>
  Uint8Array.from(
    [...text].flatMap((character) => {
      const code = character.charCodeAt(0);
      return order === 'le' ? [code % 256, Math.floor(code / 256)] : [Math.floor(code / 256), code % 256];
    })
  );

const utf8 = (text: string): Uint8Array => new TextEncoder().encode(text);

const read = (file: Uint8Array, extension: string): string => new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(utf8Bytes(file, extension));

describe('a text file turned into UTF-8', () => {
  it('leaves valid UTF-8 as it is, to the byte', () => {
    const files: ReadonlyArray<readonly [string, Uint8Array]> = [
      ['csv', utf8('Name;Preis\n')],
      ['csv', utf8('Café;5 €\nMüller;7\n')],
      ['csv', utf8('\uFEFFCafé\n')],
      ['html', utf8('<meta charset="windows-1252"><p>Résumé</p>')],
      ['xml', utf8('<?xml version="1.0" encoding="ISO-8859-1"?><a>é</a>')],
      ['xml', utf8('<?xml version="1.0" encoding="utf-16"?><a>é</a>')],
      ['csv', utf8('a;b\0;c\nd;e;f\n')],
      ['txt', new Uint8Array()],
    ];

    for (const [name, file] of files) expect(utf8Bytes(file, name)).toBe(file);
  });

  it('reads Windows-1252 when the file is not UTF-8, for each kind of text', () => {
    for (const kind of ['csv', 'htm', 'html', 'ics', 'json', 'log', 'md', 'sarif', 'txt', 'xml', 'yaml', 'yml']) {
      expect(read(bytes('Caf\u00E9 M\u00FCller 5 \u0080'), kind)).toBe('Café Müller 5 €');
    }
  });

  it('leaves a file of another kind, or with no kind, as it is', () => {
    const file = bytes('Caf\u00E9');

    for (const name of ['docx', 'eml', 'msg', 'zip', '']) expect(utf8Bytes(file, name)).toBe(file);
  });
});

describe('a UTF-16 text file', () => {
  it('is read in the byte order of its mark, which goes', () => {
    expect(read(utf16('\uFEFFName\tCafé\n', 'le'), 'csv')).toBe('Name\tCafé\n');
    expect(read(utf16('\uFEFFName\tCafé\n', 'be'), 'csv')).toBe('Name\tCafé\n');
    expect(read(utf16('\uFEFFДоговор', 'le'), 'txt')).toBe('Договор');
    expect(read(utf16('\uFEFFДоговор', 'be'), 'txt')).toBe('Договор');
    expect(read(utf16('\uFEFF<?xml version="1.0" encoding="UTF-16"?><a>é</a>', 'le'), 'xml')).toBe('<?xml version="1.0" encoding="UTF-16"?><a>é</a>');
  });

  it('keeps its text when its last character is cut', () => {
    expect(read(utf16('\uFEFFCafé', 'le').slice(0, -1), 'csv')).toBe('Caf\uFFFD');
  });

  it('is read without a mark when most of its characters are Latin letters', () => {
    expect(read(utf16('Name;Café €\n', 'le'), 'csv')).toBe('Name;Café €\n');
    expect(read(utf16('Name;Café €\n', 'be'), 'csv')).toBe('Name;Café €\n');
  });

  it('stays as it is without a mark when it is not clear', () => {
    const halfLatin = utf16('abДо', 'le');
    const halfLatinBig = utf16('abДо', 'be');
    const cut = utf16('Name;Preis', 'le').slice(0, -1);
    const cutBig = utf16('Name;Preis', 'be').slice(0, -1);
    const zeroFirst = bytes('a\0b\0c\0d\0\0e');
    const zeroLast = bytes('\0a\0b\0c\0de\0');

    for (const file of [halfLatin, halfLatinBig, cut, cutBig, zeroFirst, zeroLast]) expect(utf8Bytes(file, 'csv')).toBe(file);
  });

  it('needs both bytes of the mark', () => {
    expect(read(bytes('\u00FFa'), 'txt')).toBe('ÿa');
    expect(read(bytes('\u00FEa'), 'txt')).toBe('þa');
    expect(read(bytes('a\u00FE'), 'txt')).toBe('aþ');
    expect(read(bytes('a\u00FF'), 'txt')).toBe('aÿ');
  });
});

describe('a page or an XML file that names its character set', () => {
  it('is read in it', () => {
    expect(read(bytes('<html><head><meta charset="windows-1250"></head><p>\u009Cr\u00F3da</p>'), 'html')).toContain('<p>śróda</p>');
    expect(read(bytes('<META HTTP-EQUIV="Content-Type" CONTENT="text/html; charset=iso-8859-15"><p>5 \u00A4</p>'), 'htm')).toContain('<p>5 €</p>');
    expect(read(bytes("<?xml version='1.0' encoding = 'ISO-8859-15'?><a>5 \u00A4</a>"), 'xml')).toContain('<a>5 €</a>');
    expect(read(bytes('\r\n<?xml version="1.0" encoding="koi8-r"?><a>\u00C1</a>'), 'xml')).toContain('<a>а</a>');
  });

  it('takes the name from the tag that has one', () => {
    expect(read(bytes('<pre><?xml version="1.0" encoding="windows-1250"?></pre><p>\u009C</p>'), 'html')).toContain('<p>œ</p>');
    expect(read(bytes('<meta name="author" content="A"><meta charset=windows-1250><p>\u009C</p>'), 'html')).toContain('<p>ś</p>');
    expect(read(bytes('<p>charset=windows-1250</p><p>\u009C</p>'), 'html')).toContain('<p>œ</p>');
  });

  it('is read as Windows-1252 when the name is no help', () => {
    for (const name of ['utf-8', 'UTF8', 'utf-16', 'utf-16be', 'unicode', 'unicode-1-1-utf-8', 'no-such-set']) {
      expect(read(bytes(`<meta charset="${name}"><p>\u00E9</p>`), 'html')).toContain('<p>é</p>');
    }
  });

  it('keeps a character that the named set does not have as a sign, and the rest of the text', () => {
    expect(read(bytes('<meta charset="shift_jis"><p>\u0083e\u0083X\u0083g \u00FF</p>'), 'html')).toContain('<p>テスト \uFFFD</p>');
  });

  it('is not asked for in a kind that has no such name, nor far below the top', () => {
    expect(read(bytes('<meta charset="windows-1250">\u009C'), 'txt')).toEndWith('œ');
    expect(read(bytes(`${' '.repeat(4096)}<meta charset="windows-1250">\u009C`), 'html')).toEndWith('œ');
  });
});

describe('a file that is damaged, or no text', () => {
  it('stays UTF-8 when only a few of its characters are damaged', () => {
    const cut = utf8('Café Müller é').slice(0, -1);
    const marked = Uint8Array.from([...utf8('\uFEFFName;'), 0xe9]);

    expect(read(cut, 'csv')).toBe('Café Müller \uFFFD');
    expect(read(marked, 'csv')).toBe('Name;\uFFFD');
  });

  it('stays UTF-8 when it has one good character and its last one is cut', () => {
    expect(read(utf8('Café,1\nx é').slice(0, -1), 'csv')).toBe('Café,1\nx \uFFFD');
    expect(read(bytes('CAF\u00C9'), 'csv')).toBe('CAFÉ');
    expect(read(bytes('\u00ABCAF\u00C9\u00BB'), 'csv')).toBe('«CAFÉ»');
  });

  it('is Windows-1252 when as many characters are damaged as good', () => {
    expect(read(bytes('\u00C3\u00A9 \u00E9;'), 'csv')).toBe('Ã© é;');
    expect(read(bytes('\u00E9\u007F\u007F'), 'csv')).toBe('é\u007F\u007F');
  });

  it('needs the whole mark of UTF-8', () => {
    expect(read(bytes('\u00EF\u00BBa'), 'csv')).toBe('ï»a');
    expect(read(bytes('\u00EFa\u00BF'), 'csv')).toBe('ïa¿');
    expect(read(bytes('a\u00BB\u00BF'), 'csv')).toBe('a»¿');
  });

  it('leaves a program or a picture under the name of a text as it is', () => {
    const picture = bytes('\u0089PNG\r\n\u001A\n\0\0\0\rIHDR');
    const wide = bytes('\u00FF\u00FEa\0\0\0');
    const signs = bytes(`\u00E9\u0001\u0002${'a'.repeat(36)}`);
    const oneZero = bytes(`\u00E9\0${'a'.repeat(100)}`);

    for (const file of [picture, wide, signs, oneZero]) expect(utf8Bytes(file, 'txt')).toBe(file);
  });

  it('reads a text with a few control characters', () => {
    expect(read(bytes(`\u00E9\u0001\u0002${'a'.repeat(37)}`), 'txt')).toStartWith('é');
    expect(read(bytes('\u00E9\t\n\u000B\f\r\u001A\u001B'), 'log')).toBe('é\t\n\u000B\f\r\u001A\u001B');
    expect(read(bytes('\u00E9    '), 'log')).toBe('é    ');
  });
});

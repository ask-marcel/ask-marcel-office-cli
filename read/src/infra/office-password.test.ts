import { describe, expect, it } from 'bun:test';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import * as XLSX from 'xlsx';
import { buildSampleDoc, buildSampleDocx } from '../test-helpers/office-fixtures.ts';
import type { GraphError } from './graph-client.ts';
import { extractDocText } from './legacy-doc-extractor.ts';
import { mammothToHtml } from './mammoth-adapter.ts';
import { extractOoxmlMedia } from './ooxml-media-extractor.ts';
import { openOoxmlZip } from './ooxml-zip-adapter.ts';

// The container that Office makes for a file with a password, with made-up bytes in place of the locked package.
const container = (streams: ReadonlyArray<string>): Uint8Array => {
  const box = XLSX.CFB.utils.cfb_new();
  for (const name of streams) XLSX.CFB.utils.cfb_add(box, `/${name}`, new Uint8Array(4096).fill(7));
  return new Uint8Array(XLSX.CFB.write(box, { type: 'buffer' }) as Uint8Array);
};
const LOCKED = container(['EncryptionInfo', 'EncryptedPackage']);

// A .doc as Word writes it when a password closes it: the same container, with the bit set in the head of its text.
const lockedDoc = async (): Promise<Uint8Array> => {
  const doc = (await buildSampleDoc()).slice();
  const head = Array.from({ length: Math.floor(doc.length / 512) }, (_, sector) => sector * 512).find((at) => doc[at] === 0xec && doc[at + 1] === 0xa5) ?? 0;
  doc[head + 0x0b] = Number(doc[head + 0x0b]) | 0x01;
  return doc;
};

const locked = (kind: string): Result<never, GraphError> => ({
  ok: false,
  error: {
    type: 'api_error',
    status: 415,
    message: `${kind} is password-protected — it cannot be read without the password. Ask the sender for a copy without a password, or open it with the password and save it without one.`,
  },
});

const READERS = [
  ['the text of a .docx', 'docx', 'docx conversion failed: ', mammothToHtml],
  ['the parts of an Office file', 'the Office file', 'ooxml zip parse failed: ', openOoxmlZip],
  ['the pictures of an Office file', 'the Office file', 'ooxml media extraction failed: ', extractOoxmlMedia],
] as const;

describe.each(READERS)('reading %s', (_what, kind, failed, read) => {
  it('says that a password closes the file', async () => {
    expect(await read(LOCKED)).toEqual(locked(kind));
  });

  it.each([
    ['closed by a rights policy, which no password opens', container(['EncryptedPackage'])],
    ['that only says how a package is locked', container(['EncryptionInfo'])],
    ['that is another OLE file', container(['PowerPoint Document'])],
    ['cut after its first bytes', LOCKED.slice(0, 100)],
    ['that is no OLE file, with the same first bytes but one', new Uint8Array([...LOCKED.slice(0, 7), 0, ...LOCKED.slice(8)])],
  ])('keeps the words of the reader for a file %s', async (_name, bytes) => {
    const result = await read(bytes);

    expect(result).toMatchObject({ ok: false, error: { type: 'api_error', status: 500 } });
    expect(!result.ok && result.error.message.startsWith(failed)).toBe(true);
  });

  it('reads a file with no password as before', async () => {
    expect((await read(await buildSampleDocx())).ok).toBe(true);
  });
});

describe('reading the text of a .doc', () => {
  it('says that a password closes it, and gives no noise as its text', async () => {
    expect(await extractDocText(await lockedDoc())).toEqual(locked('doc'));
  });

  it('reads one with no password as before', async () => {
    expect((await extractDocText(await buildSampleDoc())).ok).toBe(true);
  });
});

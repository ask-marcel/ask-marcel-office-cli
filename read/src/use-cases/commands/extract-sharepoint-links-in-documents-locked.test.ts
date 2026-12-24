import { describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import * as XLSX from 'xlsx';
import { CONVERTERS } from '../../infra/converters.ts';
import { createExecute } from './extract-sharepoint-links-in-documents.ts';

// The container that Office makes for a file with a password, with made-up bytes in place of the locked package.
const container = (streams: ReadonlyArray<string>): Uint8Array => {
  const box = XLSX.CFB.utils.cfb_new();
  for (const name of streams) XLSX.CFB.utils.cfb_add(box, `/${name}`, new Uint8Array(4096).fill(7));
  return new Uint8Array(XLSX.CFB.write(box, { type: 'buffer' }) as Uint8Array);
};

const linksOf = async (bytes: Uint8Array): Promise<unknown> => {
  const graph = fakeReadGraph({ getBinary: async () => ok({ contentType: 'application/octet-stream', size: bytes.length, base64: Buffer.from(bytes).toString('base64') }) });
  return createExecute(CONVERTERS)(graph, { driveId: 'd1', itemId: 'i1' });
};

describe('the links of an Office file that is no zip', () => {
  it('say that a password closes the file, which can hold links', async () => {
    expect(await linksOf(container(['EncryptionInfo', 'EncryptedPackage']))).toMatchObject({
      ok: false,
      error: { type: 'api_error', status: 415, message: expect.stringMatching(/^the Office file is password-protected — /) },
    });
  });

  it.each([
    ['an old Office file with no password', container(['PowerPoint Document'])],
    ['a file closed by a rights policy', container(['EncryptedPackage'])],
    ['a file of another kind', new TextEncoder().encode('%PDF-1.7')],
  ])('keep the words of before for %s', async (_name, bytes) => {
    expect(await linksOf(bytes)).toMatchObject({ ok: false, error: { type: 'api_error', status: 400, message: expect.stringMatching(/^not a zip-based Office document/) } });
  });
});

import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { CONVERTERS } from '../../infra/converters.ts';
import type { Converters } from '../ports/converters.ts';
import { createExecute as driveItemZip } from './convert-drive-item-zip-to-markdown.ts';
import { createExecute as mailZip } from './convert-mail-attachment-zip-to-markdown.ts';
import { convertZipArchive } from './zip-archive-to-markdown.ts';
import type { ZipArchiveResult } from './zip-archive-to-markdown.ts';

const BROKEN: GraphError = {
  type: 'api_error',
  status: 400,
  message: 'the document is broken',
};
const text = (path: string): { readonly path: string; readonly bytes: Uint8Array } => ({
  path,
  bytes: new TextEncoder().encode('Hello'),
});

// The converters with an archive of these files; a Word file reads as one line, and its pictures come from `media`.
const convertersWith = (paths: ReadonlyArray<string>, media: Awaited<ReturnType<Converters['extractOoxmlMedia']>> = ok([])): Converters => ({
  ...CONVERTERS,
  openZipEntries: async () => ok(paths.map((path) => text(path))),
  mammothToHtml: async () => ok('<p>Word text</p>'),
  extractOoxmlMedia: async () => media,
});

const archiveOf = async (converters: Converters, includeImages: boolean): Promise<ZipArchiveResult> => {
  const result = await convertZipArchive(converters, new Uint8Array(), {
    includeMetadata: false,
    includeImages,
  });
  if (!result.ok) throw new Error(result.error.message);
  return result.value;
};

describe('naming the files of an archive that the answer does not hold', () => {
  it('both zip commands give each file that does not convert with its path and the error its note is made from', async () => {
    const converters = convertersWith(['notes.txt', 'photo.png']);
    const zip: Result<unknown, GraphError> = ok({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: 'a.zip',
      contentBytes: 'UEsF',
    });
    const graph = fakeReadGraph({
      get: async () => zip,
      getBinary: async () => ok({ contentType: 'application/zip', size: 3, base64: 'UEsF' }),
    });
    const answers = [await driveItemZip(converters)(graph, { driveId: 'd1', itemId: 'i1' }), await mailZip(converters)(graph, { messageId: 'm1', attachmentId: 'a1' })];
    for (const answer of answers) {
      if (!answer.ok) throw new Error(answer.error.message);
      const { files, missing } = answer.value as ZipArchiveResult;

      expect(files.map((file) => file.path)).toEqual(['notes.txt', 'photo.png']);
      expect(missing).toMatchObject([
        {
          part: 'file',
          reason: 'not-converted',
          name: 'photo.png',
          error: { type: 'api_error', message: files[1]?.note },
        },
      ]);
    }
  });

  it('the files after the first 100 are given as a count, after the ones that do not convert', async () => {
    const paths = ['photo.png', ...Array.from({ length: 101 }, (_, at) => `f${at}.txt`)];

    expect((await archiveOf(convertersWith(paths), false)).missing).toMatchObject([
      { part: 'file', reason: 'not-converted', name: 'photo.png' },
      { part: 'file', reason: 'limit', count: 2, read: 100 },
    ]);
  });

  it('an archive of 100 files is whole', async () => {
    const paths = Array.from({ length: 100 }, (_, at) => `f${at}.txt`);
    const whole = await archiveOf(convertersWith(paths), false);

    expect(whole.count).toBe(100);
    expect(whole).not.toHaveProperty('missing');
    expect(whole).not.toHaveProperty('truncated');
  });

  it('pictures that could not be read out of a document are named, only when they were asked for', async () => {
    const converters = convertersWith(['report.docx', 'notes.txt'], err(BROKEN));
    const asked = await archiveOf(converters, true);

    expect(asked.missing).toEqual([
      {
        part: 'picture',
        reason: 'unreadable',
        name: 'report.docx',
        error: BROKEN,
      },
    ]);
    expect(asked.files[0]).not.toHaveProperty('images');
    expect(asked.files[0]).not.toHaveProperty('missing');
    expect(await archiveOf(converters, false)).not.toHaveProperty('missing');
  });

  it('nothing is missing when every file converts and its pictures came, or it can hold none', async () => {
    const media = ok([{ path: 'word/media/image1.png', bytes: new Uint8Array([1]) }]);
    const whole = await archiveOf(convertersWith(['report.docx', 'notes.txt'], media), true);

    expect(whole).not.toHaveProperty('missing');
    expect(whole.files[0]?.images).toHaveLength(1);
  });
});

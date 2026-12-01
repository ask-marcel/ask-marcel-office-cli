import { afterAll, beforeAll, describe, expect, it } from 'bun:test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { ReadOnlyFileSystem } from '../index.ts';
import { commands, createLocalFileReader } from '../index.ts';

// The local commands read one file from the disk of the program. A program
// that uses the library gives them the reader that the library exports, or a
// reader of its own: an object with `readBytes` and nothing else.

let folder = '';

beforeAll(() => {
  folder = mkdtempSync(join(tmpdir(), 'local-file-reader-'));
  writeFileSync(join(folder, 'prices.csv'), 'Product,Price\nWidget,9.99\n');
});

afterAll(() => {
  rmSync(folder, { recursive: true, force: true });
});

const local = (name: string): NonNullable<(typeof commands)[string]['executeLocal']> => {
  const run = commands[name]?.executeLocal;
  if (run === undefined) throw new Error(`${name} has no local run`);
  return run;
};

describe('the file reader that the read library exports for the local commands', () => {
  it('has the read of the bytes of a file, and no function that writes or deletes', () => {
    expect(Object.keys(createLocalFileReader())).toEqual(['readBytes']);
  });

  it('reads the bytes of a file on the disk', async () => {
    const bytes = await createLocalFileReader().readBytes(join(folder, 'prices.csv'));
    expect(bytes).toEqual(ok(new Uint8Array(new TextEncoder().encode('Product,Price\nWidget,9.99\n'))));
  });

  it('says that a file is not there', async () => {
    expect(await createLocalFileReader().readBytes(join(folder, 'absent.csv'))).toEqual(err({ type: 'not_found' }));
  });

  it('lets convert-local-file-to-markdown of the library convert a file on the disk', async () => {
    const result = await local('convert-local-file-to-markdown')(createLocalFileReader(), { path: join(folder, 'prices.csv') });
    expect(result).toMatchObject(ok({ contentType: 'text/markdown', text: '| Product | Price |\n| --- | --- |\n| Widget | 9.99 |' }));
  });

  it('lets extract-local-file-images of the library answer 404 for a file that is not there', async () => {
    const path = join(folder, 'absent.pdf');
    expect(await local('extract-local-file-images')(createLocalFileReader(), { path })).toEqual(err({ type: 'api_error', status: 404, message: `local file not found: ${path}` }));
  });

  it('lets a program give a reader of its own, which is only a function that returns the bytes', async () => {
    const own: ReadOnlyFileSystem = { readBytes: async () => ok(new TextEncoder().encode('a,b\n1,2')) };
    expect(await local('convert-local-file-to-markdown')(own, { path: 'memory.csv' })).toMatchObject(ok({ text: '| a | b |\n| --- | --- |\n| 1 | 2 |' }));
  });

  it('tells a program that calls execute of a local command to call executeLocal with the reader of the library', async () => {
    for (const name of ['convert-local-file-to-markdown', 'extract-local-file-images']) {
      const result = await commands[name]?.execute({} as never, { path: 'report.docx' });
      expect(result).toEqual(
        err({
          type: 'api_error',
          status: 400,
          message: `${name} reads a file on your disk, not Graph. Call \`executeLocal(createLocalFileReader(), params)\`: the read library exports \`createLocalFileReader\`. The CLI does this itself.`,
        })
      );
    }
  });
});

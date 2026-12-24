import { afterAll, describe, expect, it } from 'bun:test';
import { mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createBunFileSystem } from './filesystem-bun.ts';
import { createNodeFileSystem } from './filesystem-node.ts';

const root = mkdtempSync(join(tmpdir(), 'folder-size-'));
afterAll(() => rmSync(root, { recursive: true, force: true }));
mkdirSync(join(root, 'browser', 'inside'), { recursive: true });
writeFileSync(join(root, 'browser', 'a'), '12345');
writeFileSync(join(root, 'browser', 'inside', 'b'), '123');

describe.each([
  ['the Node adapter', createNodeFileSystem],
  ['the Bun adapter', createBunFileSystem],
] as const)('%s: sizeOf', (_name, create) => {
  it('adds the bytes of each file below the folder', async () => {
    expect(await create().sizeOf(join(root, 'browser'))).toEqual({ ok: true, value: 8 });
  });

  it('fails for a folder that is not there', async () => {
    expect(await create().sizeOf(join(root, 'gone'))).toMatchObject({ ok: false, error: { type: 'io_failed' } });
  });
});

// A person on Windows needs a special right to make a link.
describe.skipIf(process.platform === 'win32')('a link in the folder', () => {
  it('counts for nothing, also when it leads back to the folder', async () => {
    symlinkSync(join(root, 'browser'), join(root, 'browser', 'inside', 'again'));
    symlinkSync(join(root, 'browser', 'a'), join(root, 'browser', 'same'));
    expect(await createNodeFileSystem().sizeOf(join(root, 'browser'))).toEqual({ ok: true, value: 8 });
  });
});

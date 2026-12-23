import { afterEach, describe, expect, it } from 'bun:test';
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { NewFileClaims } from '../use-cases/ports/filesystem.ts';
import { createBunFileSystem } from './filesystem-bun.ts';
import { createNodeFileSystem } from './filesystem-node.ts';

// The claim of a new output file. On Windows an exclusive open goes through a
// link whose target is missing, so the claim looks for a link first. The
// lock of the token cache does not use it.

const ADAPTERS: ReadonlyArray<readonly [string, () => NewFileClaims]> = [
  ['the Node adapter', createNodeFileSystem],
  ['the Bun adapter', createBunFileSystem],
];

const dirs: Array<string> = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'claim-new-'));
  dirs.push(dir);
  return dir;
};

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

describe.each(ADAPTERS)('%s: claimNew', (_name, create) => {
  it('makes an empty file, and the folder of the file', async () => {
    const path = join(scratch(), 'new/a.md');
    expect(await create().claimNew(path)).toEqual({ ok: true, value: undefined });
    expect(statSync(path).size).toBe(0);
  });

  it('refuses a file and a link, and changes nothing', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'a.md'), 'my own notes');
    symlinkSync(join(dir, 'missing.md'), join(dir, 'link.md'));
    expect(await create().claimNew(join(dir, 'a.md'))).toEqual({ ok: false, error: { type: 'already_exists' } });
    expect(await create().claimNew(join(dir, 'link.md'))).toEqual({ ok: false, error: { type: 'already_exists' } });
    expect([readFileSync(join(dir, 'a.md'), 'utf8'), existsSync(join(dir, 'missing.md'))]).toEqual(['my own notes', false]);
  });

  it('answers io_failed when a file is where the folder must be', async () => {
    const dir = scratch();
    writeFileSync(join(dir, 'file'), '');
    expect(await create().claimNew(join(dir, 'file/a.md'))).toMatchObject({ ok: false, error: { type: 'io_failed' } });
  });

  it('answers io_failed for a name that the system does not take', async () => {
    expect(await create().claimNew(join(scratch(), 'a\0b.md'))).toMatchObject({ ok: false, error: { type: 'io_failed' } });
  });
});

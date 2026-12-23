import { afterEach, describe, expect, it } from 'bun:test';
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createNodeFileSystem } from './filesystem-node.ts';

// The lock of the token cache was empty for a moment after its create, and a
// waiter could take it for the rest of a crash and remove it (2026-12-23).

const dirs: Array<string> = [];
const scratch = (): string => {
  const dir = mkdtempSync(join(tmpdir(), 'create-exclusive-'));
  dirs.push(dir);
  return dir;
};

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

describe('a file that is created only when absent', () => {
  it('has its content from its first moment', async () => {
    const dir = scratch();
    const content = 'x'.repeat(200_000);
    const fs = createNodeFileSystem();
    const sizes: Array<number> = [];
    for (let i = 0; i < 40; i += 1) {
      const path = join(dir, `${i}`);
      let done = false;
      const create = fs.createExclusive(path, content, 0o600).finally(() => {
        done = true;
      });
      while (!done) {
        const size = statSync(path, { throwIfNoEntry: false })?.size;
        if (size !== undefined) sizes.push(size);
        await new Promise((resolve) => setImmediate(resolve));
      }
      await create;
    }
    expect(sizes.filter((size) => size !== content.length)).toEqual([]);
  });

  it('goes to one of ten callers, and leaves no other file', async () => {
    const dir = scratch();
    const results = await Promise.all(Array.from({ length: 10 }, (_, i) => createNodeFileSystem().createExclusive(join(dir, 'lock'), `${i}`, 0o600)));
    const winners = results.flatMap((result, i) => (result.ok ? [`${i}`] : []));
    expect(winners).toEqual([readFileSync(join(dir, 'lock'), 'utf8')]);
    expect(results.filter((result) => !result.ok && result.error.type === 'already_exists').length).toBe(9);
    expect(readdirSync(dir)).toEqual(['lock']);
  });

  // A name with room for itself and not for the other name of the first step:
  // it stands for each disk where that step fails, for example one with no hard links.
  it.skipIf(process.platform === 'win32')('is created by an exclusive open when the first way fails', async () => {
    const path = join(scratch(), 'n'.repeat(240));
    expect(await createNodeFileSystem().createExclusive(path, 'content', 0o600)).toEqual({ ok: true, value: undefined });
    expect(readFileSync(path, 'utf8')).toBe('content');
    expect(await createNodeFileSystem().createExclusive(path, 'other', 0o600)).toEqual({ ok: false, error: { type: 'already_exists' } });
  });
});

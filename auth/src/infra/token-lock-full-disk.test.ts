import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createTokenCacheLock } from './token-cache-lock.ts';

// The last free block of the disk went to the lock. Its removal needs a claim, and
// there is no room for the content of one.

const LOCK = '/virtual/token-cache.json.lock';
const FULL = err({ type: 'io_failed' as const, message: 'ENOSPC' });

const diskWithOneBlock = (emptyFiles: boolean): { readonly fs: FileSystemFake; readonly made: string[] } => {
  const inner = createFileSystemFake();
  const made: string[] = [];
  const createExclusive: FileSystemFake['createExclusive'] = async (path, content, mode) => {
    if (path !== LOCK && (content !== '' || !emptyFiles)) return FULL;
    made.push(`${path} ${mode.toString(8)}`);
    return inner.createExclusive(path, content, mode);
  };
  return { fs: { ...inner, createExclusive }, made };
};
const hold = async (fs: FileSystemFake): Promise<unknown> => {
  const deps = { fs, lockPath: LOCK, pid: 1, host: 'here', now: () => 0, isProcessAlive: () => true, wait: async () => undefined, newOwnerId: () => 'the-owner' };
  return createTokenCacheLock(deps).withLock('refresh', 0, async () => 'done');
};

describe('the lock on a full disk', () => {
  it('goes away with an empty claim, which goes away too', async () => {
    const { fs, made } = diskWithOneBlock(true);
    expect(await hold(fs)).toEqual(ok('done'));
    expect(made).toEqual([`${LOCK} 600`, `${LOCK}.the-owner.0 600`]);
    expect([fs.has(LOCK), fs.has(`${LOCK}.the-owner.0`)]).toEqual([false, false]);
  });

  it('stays when there is no room for an empty file, and the answer of the call stays good', async () => {
    const { fs } = diskWithOneBlock(false);
    expect(await hold(fs)).toEqual(ok('done'));
    expect(fs.has(LOCK)).toBe(true);
  });
});

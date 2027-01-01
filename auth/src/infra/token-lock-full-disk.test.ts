import { describe, expect, it } from 'bun:test';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { LockError } from './token-cache-lock.ts';
import { createTokenCacheLock } from './token-cache-lock.ts';

// The last free block of the disk went to the lock. Its removal needs a claim, and
// there is no room for one. The holder may then remove its own lock with no claim,
// but only while no other process can take it over.

const LOCK = '/virtual/token-cache.json.lock';
const CLAIM = `${LOCK}.the-owner.0`;
const FULL = err({ type: 'io_failed' as const, message: 'ENOSPC' });
const MINUTE = 60_000;

const fullDisk = (): FileSystemFake => {
  const inner = createFileSystemFake();
  const createExclusive: FileSystemFake['createExclusive'] = async (path, content, mode) => (path === LOCK || inner.has(path) ? inner.createExclusive(path, content, mode) : FULL);
  return { ...inner, createExclusive };
};

// One hold of a refresh, whose time is 2 minutes. `during` is what happens meanwhile; it gives the time at the end.
type Held = { readonly fs: FileSystemFake; readonly during?: () => number; readonly isProcessAlive?: () => boolean };
const hold = async ({ fs, during = (): number => 0, isProcessAlive = (): boolean => true }: Held): Promise<Result<string, LockError>> => {
  let now = 0;
  const lock = createTokenCacheLock({ fs, lockPath: LOCK, pid: 1, host: 'here', now: () => now, isProcessAlive, wait: async () => undefined, newOwnerId: () => 'the-owner' });
  return lock.withLock('refresh', 0, async () => {
    now = during();
    return 'done';
  });
};
const lockOf = (owner: string): string => JSON.stringify({ owner, pid: 2, host: 'here', startedAt: 0, purpose: 'refresh' });

describe('the lock on a full disk', () => {
  it.each([
    ['at once', 0],
    ['just before half of its time', MINUTE - 1],
  ])('is removed by its holder %s', async (_name, end) => {
    const fs = fullDisk();
    expect(await hold({ fs, during: () => end })).toEqual(ok('done'));
    expect(fs.has(LOCK)).toBe(false);
  });

  it.each([
    ['from half of its time on', MINUTE],
    ['after its time', 3 * MINUTE],
    ['when the clock went back', -MINUTE],
  ])('stays %s, because another process may take it over', async (_name, end) => {
    const fs = fullDisk();
    expect(await hold({ fs, during: () => end })).toEqual(ok('done'));
    expect(fs.has(LOCK)).toBe(true);
  });

  it('stays when it is the lock of another process by then', async () => {
    const fs = fullDisk();
    await hold({
      fs,
      during: () => {
        fs.seed(LOCK, lockOf('another'));
        return 0;
      },
    });
    expect(fs.snapshot(LOCK)).toBe(lockOf('another'));
  });

  it('stays when another process claimed its removal, also when that process ended', async () => {
    const fs = fullDisk();
    await hold({
      fs,
      during: () => {
        fs.seed(CLAIM, JSON.stringify({ pid: 2, host: 'here', startedAt: 0 }));
        return 0;
      },
      isProcessAlive: () => false,
    });
    expect(fs.has(LOCK)).toBe(true);
  });

  it('is not removed by a process that waits for it, also when its holder ended', async () => {
    const fs = fullDisk();
    fs.seed(LOCK, lockOf('the-one-that-ended'));
    expect(await hold({ fs, isProcessAlive: () => false })).toMatchObject({ ok: false, error: { type: 'lock_busy' } });
    expect(fs.snapshot(LOCK)).toBe(lockOf('the-one-that-ended'));
  });
});

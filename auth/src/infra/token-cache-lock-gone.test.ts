import { afterEach, describe, expect, it } from 'bun:test';
import { mkdtempSync, rmSync, symlinkSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { TokenCacheLockDeps } from './token-cache-lock.ts';
import { createTokenCacheLock } from './token-cache-lock.ts';

// A lock path that is a link to a missing file is "already there" for the
// create and "gone" for the read. The lock then tried again at once, for ever
// (review of the MCP answers, 2026-12-23).

const LOCK = '/virtual/token-cache.json.lock';
const LOOKS_LIMIT = 200;

type Bench = { readonly deps: TokenCacheLockDeps; readonly waits: Array<number>; readonly creates: () => number };

const bench = (fs: TokenCacheLockDeps['fs'], lockPath = LOCK): Bench => {
  const waits: Array<number> = [];
  let clock = 0;
  let creates = 0;
  const counted: TokenCacheLockDeps['fs'] = {
    ...fs,
    createExclusive: async (...args) => {
      creates += 1;
      // The faulty lock never ends: this end makes it a failed test.
      if (creates > LOOKS_LIMIT) return { ok: false, error: { type: 'io_failed', message: 'the lock tries for ever' } };
      return fs.createExclusive(...args);
    },
  };
  const wait = async (ms: number): Promise<void> => {
    waits.push(ms);
    clock += ms;
  };
  const deps = { fs: counted, lockPath, pid: 1000, host: 'here', now: () => clock, isProcessAlive: () => false, wait, newOwnerId: () => 'me' };
  return { deps, waits, creates: () => creates };
};

const dirs: Array<string> = [];
afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

const neverRuns = async (): Promise<string> => 'ran';

describe('a token cache lock that is there for the create and gone for the read', () => {
  it('gives up at its time limit, with a pause between the tries', async () => {
    const { deps, waits } = bench({ ...createFileSystemFake(), createExclusive: async () => ({ ok: false, error: { type: 'already_exists' } }) });
    expect(await createTokenCacheLock(deps).withLock('refresh', 300, neverRuns)).toEqual({ ok: false, error: { type: 'lock_busy', purpose: 'unknown' } });
    expect(waits).toEqual([100, 100, 100]);
  });

  it.skipIf(process.platform === 'win32')('gives up on a real link to a missing file', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'lock-link-'));
    dirs.push(dir);
    symlinkSync(join(dir, 'missing'), join(dir, 'lock'));
    const { deps } = bench(createNodeFileSystem(), join(dir, 'lock'));
    expect(await createTokenCacheLock(deps).withLock('refresh', 50, neverRuns)).toEqual({ ok: false, error: { type: 'lock_busy', purpose: 'unknown' } });
  });

  it('gives up on a stale lock that cannot be removed', async () => {
    const fs = createFileSystemFake();
    fs.seed(LOCK, JSON.stringify({ owner: 'other', pid: 4242, host: 'here', startedAt: 0, purpose: 'refresh' }));
    const { deps } = bench({ ...fs, deleteIfExists: async () => ({ ok: false, error: { type: 'io_failed', message: 'EACCES' } }) });
    expect(await createTokenCacheLock(deps).withLock('refresh', 300, neverRuns)).toEqual({ ok: false, error: { type: 'lock_busy', purpose: 'unknown' } });
  });

  it('is taken at once when the holder released it between the two steps', async () => {
    const fs = createFileSystemFake();
    let first = true;
    const released: TokenCacheLockDeps['fs'] = {
      ...fs,
      createExclusive: async (...args) => {
        if (!first) return fs.createExclusive(...args);
        first = false;
        return { ok: false, error: { type: 'already_exists' } };
      },
    };
    const { deps, waits, creates } = bench(released);
    expect(await createTokenCacheLock(deps).withLock('refresh', 0, neverRuns)).toEqual({ ok: true, value: 'ran' });
    expect([waits, creates()]).toEqual([[], 2]);
  });
});

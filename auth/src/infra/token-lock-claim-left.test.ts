import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createAuthManager } from './auth-browser.ts';
import { createTokenCacheLock } from './token-cache-lock.ts';
import type { TokenCacheLock } from './token-cache-lock.ts';

/*
 * A claim that stays (token-lock-removal.ts) while its process seems alive: a
 * new process has its number after a restart, the host has a new name, or its
 * deletes fail. It blocked each sign-in for 24 hours, with an error that named a
 * process that was not there (review, 2026-12-23).
 */

const LOCK = '/virtual/token-cache.json.lock';
const CLAIM = `${LOCK}.other.0`;
const MINUTE = 60_000;
const NOW = 100 * MINUTE;
const HOLDER = JSON.stringify({ owner: 'other', pid: 4242, host: 'here', startedAt: 0, purpose: 'refresh' });

const lockWithClaim = (startedAt: number, host = 'here'): TokenCacheLock => {
  const fs = createFileSystemFake();
  fs.seed(LOCK, HOLDER);
  fs.seed(CLAIM, JSON.stringify({ pid: 4242, host, startedAt }));
  let clock = NOW;
  const wait = async (ms: number): Promise<void> => {
    clock += ms;
  };
  return createTokenCacheLock({ fs, lockPath: LOCK, pid: 1000, host: 'here', now: () => clock, isProcessAlive: () => true, wait, newOwnerId: () => 'me' });
};

describe('a claim that stays while its process seems alive', () => {
  it.each([
    ['on this host', 'here'],
    ['on another host', 'before-the-new-name'],
  ])('blocks the lock for ten minutes at most, %s', async (_label, host) => {
    const old = await lockWithClaim(NOW - 10 * MINUTE - 1, host).withLock('refresh', 300, async () => 'ran');
    expect(old).toEqual({ ok: true, value: 'ran' });
    const young = await lockWithClaim(NOW - 9 * MINUTE, host).withLock('refresh', 300, async () => 'ran');
    expect(young).toEqual({ ok: false, error: { type: 'lock_busy', purpose: 'unknown', claim: CLAIM } });
  });

  it('does not block when its time is in the future, because the clock was set back', async () => {
    expect(await lockWithClaim(NOW + 60 * MINUTE).withLock('refresh', 300, async () => 'ran')).toEqual({ ok: true, value: 'ran' });
  });

  it('is named in the error of a sign-in, with what to do', async () => {
    const fs = createFileSystemFake();
    fs.seed('/virtual/token-cache.json', JSON.stringify({ access_token: 'expired', expires_on: 0, refresh_token: 'invented' }));
    const lock: TokenCacheLock = { withLock: async () => ({ ok: false, error: { type: 'lock_busy', purpose: 'unknown', claim: CLAIM } }) };
    const auth = createAuthManager({
      cachePath: '/virtual/token-cache.json',
      logger: createLoggerFake(),
      fs,
      lock,
      acquireBasicViaBrowser: false,
      recaptureSecondaryViaBrowser: false,
      recaptureElevatedViaBrowser: false,
    });
    const answer = await auth.getAccessToken();
    expect(answer.ok ? undefined : answer.error).toMatchObject({
      code: 'sign_in_in_progress',
      message: `The token cache is blocked by the file ${CLAIM}, which a {auth-bin} process left there; this call waited 20 s. It stops blocking by itself 10 minutes after it was made, so retry then. To go on now, stop all programs that use Ask Marcel and delete that file.`,
    });
  });
});

import { describe, expect, it } from 'bun:test';
import { homedir } from 'node:os';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import type { SilentTry } from '../use-cases/ports/auth-session.ts';
import type { TokenLadder } from './auth.ts';
import { createAuthManagerFromApi } from './auth-browser.ts';
import type { BrowserAuth } from './browser-auth.ts';

// What Playwright says on a computer with no Edge, no Chrome and no Chromium.
const NOT_THERE = `browserType.launchPersistentContext: Executable doesn't exist at ${homedir()}/.cache/ms-playwright/chromium-7/chrome\n║ npx playwright install ║`;
const NO_LIBRARIES = 'browserType.launchPersistentContext: \n║ Host system is missing dependencies to run browsers. ║\n║ sudo npx playwright install-deps ║';
const NO_BROWSER = 'no browser is installed that this program can start. Run `{auth-bin} install-browser` in a terminal, or install Edge or Chrome';

const CACHE_PATH = '/virtual/token-cache.json';
const now = (): number => Math.floor(Date.now() / 1000);
const throwing = (message: string): BrowserAuth => {
  const fail = async (): Promise<never> => {
    throw new Error(message);
  };
  return { acquireBothTokens: fail, acquireElevatedToken: fail, acquireChatsvcaggToken: fail, acquireIc3Token: fail, close: async () => {} };
};
const cacheOf = (own: Record<string, unknown> = {}): FileSystemFake => {
  const fs = createFileSystemFake();
  const token = unsignedJwt({ aud: 'https://graph.microsoft.com', exp: now() + 3600 });
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: token, expires_on: now() + 3600, refresh_token: '', ...own }));
  return fs;
};
const managerOf = (message: string, fs = cacheOf()): TokenLadder => {
  const freeLock = { withLock: async <T>(_purpose: unknown, _budget: unknown, task: () => Promise<T>) => ok(await task()) };
  return createAuthManagerFromApi(throwing(message), CACHE_PATH, '/virtual/profile', createLoggerFake(), fs, true, undefined, true, true, undefined, freeLock);
};

describe('a sign-in with no browser on the computer', () => {
  it('names the command that installs one, and not the one of Playwright', async () => {
    const result = await managerOf(NOT_THERE).getAccessToken({ renew: true });
    expect(result).toEqual({ ok: false, error: { type: 'auth_failed', message: `The sign-in could not open: ${NO_BROWSER}, then try again.`, code: 'browser_missing' } });
  });

  it('names the option for the system libraries when only they are missing', async () => {
    const result = await managerOf(NO_LIBRARIES).getAccessToken({ renew: true });
    expect(result).toMatchObject({
      error: {
        message: 'The sign-in could not open: the browser lacks libraries of this system. Run `{auth-bin} install-browser --with-deps` in a terminal, then try again.',
        code: 'browser_missing',
      },
    });
  });

  it('names it for the elevated token too', async () => {
    expect(await managerOf(NOT_THERE).getElevatedAccessToken()).toMatchObject({ error: { message: expect.stringContaining(NO_BROWSER), code: 'browser_missing' } });
  });

  it('keeps the words of another failure', async () => {
    expect(await managerOf('the page crashed').getAccessToken({ renew: true })).toEqual({ ok: false, error: { type: 'auth_failed', message: 'the page crashed' } });
  });
});

describe('a renewal in the background with no browser on the computer', () => {
  const noPause = (): undefined => undefined;
  const renew = async (own: Record<string, unknown> = {}): Promise<{ readonly result: unknown; readonly last: SilentTry | undefined }> => {
    const { keepAlive } = managerOf(NOT_THERE, cacheOf(own));
    const result = await keepAlive?.signInSilently({ judged: undefined, pauseAfter: noPause });
    return { result, last: await keepAlive?.lastFailedTry() };
  };

  it('names the command too, with the code of a renewal that a later run can do', async () => {
    const { result } = await renew();
    expect(result).toEqual({
      ok: false,
      error: { type: 'auth_failed', message: `The sign-in did not renew itself. The sign-in could not open: ${NO_BROWSER}, then try again.`, code: 'sign_in_not_renewed' },
    });
  });

  it('gives no pause, so the first run after the install renews the session', async () => {
    const { last } = await renew();
    expect(last).toMatchObject({ failures: 1, needsPerson: false, doubtful: false, started: false });
    expect(last?.secondsAgo).toBeGreaterThan(1_000_000);
  });

  it('leaves the record of the try before it as it was', async () => {
    const { last } = await renew({ silent_try: { at: now() - 40_000, needs_person: true, doubtful: true, failures: 3 } });
    expect(last).toMatchObject({ failures: 3, needsPerson: true, doubtful: true, started: false });
    expect(last?.secondsAgo).toBeGreaterThanOrEqual(39_999);
    expect(last?.secondsAgo).toBeLessThan(40_010);
  });
});

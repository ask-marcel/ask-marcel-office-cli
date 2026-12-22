import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { KeepAlive } from '../use-cases/ports/auth-session.ts';
import type { FetchFn } from './auth.ts';
import { createAuthManagerFromApi } from './auth-browser.ts';
import type { BothTokensResult, BrowserAuth, SignInCaptureOptions } from './browser-auth.ts';
import type { TokenCacheLock } from './token-cache-lock.ts';

// The silent sign-in of `login --keep-alive`: one short capture with the cookies
// kept. A try that gives no new session is written in the token cache, so the
// next runs do not open a window again and again. No name and no token is in it.

const CACHE_PATH = '/virtual/token-cache.json';
const now = (): number => Math.floor(Date.now() / 1000);
const A_DAY_AGO = now() - 86_400;
const graphToken = (exp: number = now() + 3600): AccessToken => accessTokenUnsafe(unsignedJwt({ exp, aud: 'https://graph.microsoft.com', oid: 'user-a', tid: 'home-tenant' }));

const MISSED = { ok: false as const, reason: 'sso_timeout' as const };
const noTeamsToken = (reason: 'sso_timeout' | 'launch_timeout' | 'navigation_failed'): BothTokensResult => {
  const failed = { ok: false as const, reason };
  return { teams: null, elevated: failed, chatsvcagg: failed, ic3: failed };
};
const signedIn = (refreshToken: string | null): BothTokensResult => ({ teams: { accessToken: graphToken(), refreshToken }, elevated: MISSED, chatsvcagg: MISSED, ic3: MISSED });

type FakeBrowser = BrowserAuth & { readonly captures: Array<SignInCaptureOptions | undefined> };
const browserThatGives = (result: BothTokensResult | Error): FakeBrowser => {
  const captures: Array<SignInCaptureOptions | undefined> = [];
  return {
    captures,
    acquireBothTokens: async (_url, options) => {
      captures.push(options);
      if (result instanceof Error) throw result;
      return result;
    },
    acquireElevatedToken: async () => MISSED,
    acquireChatsvcaggToken: async () => MISSED,
    acquireIc3Token: async () => MISSED,
    close: async () => {},
  };
};

const cacheOf = (own: Record<string, unknown> = {}): FileSystemFake => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: graphToken(), expires_on: now() + 3600, refresh_token: 'the-old-refresh-token', signed_in_at: A_DAY_AGO, ...own }));
  return fs;
};
const cached = async (fs: FileSystemFake): Promise<Record<string, unknown>> => {
  const read = await fs.readJson<Record<string, unknown>>(CACHE_PATH);
  return read.ok ? read.value : {};
};

const freeLock: TokenCacheLock = { withLock: async (_purpose, _budget, task) => ok(await task()) };
const refusing: FetchFn = async () => new Response(JSON.stringify({ error: 'invalid_grant', error_description: 'AADSTS70043: ended' }), { status: 400 });

type Setup = { readonly browser?: BrowserAuth; readonly fs?: FileSystemFake; readonly lock?: TokenCacheLock; readonly fetchFn?: FetchFn };
const keepAliveOf = ({ browser = browserThatGives(signedIn('new')), fs = cacheOf(), lock = freeLock, fetchFn = refusing }: Setup): KeepAlive => {
  const manager = createAuthManagerFromApi(browser, CACHE_PATH, '/virtual/profile', createLoggerFake(), fs, true, undefined, true, true, fetchFn, lock);
  if (manager.keepAlive === undefined) throw new Error('the manager has no keep-alive');
  return manager.keepAlive;
};

describe('a silent sign-in that Microsoft accepts', () => {
  it('runs one short capture with the cookies kept, and starts a new session', async () => {
    const browser = browserThatGives(signedIn('the-new-refresh-token'));
    const fs = cacheOf({ silent_try: { at: A_DAY_AGO, needs_person: true } });
    expect(await keepAliveOf({ browser, fs }).signInSilently()).toEqual({ ok: true, value: undefined });
    expect(browser.captures).toEqual([{ skipCacheProbe: true, keepCookies: true, silent: true }]);
    const after = await cached(fs);
    expect(after['refresh_token']).toBe('the-new-refresh-token');
    expect(after['signed_in_at']).toBeGreaterThan(A_DAY_AGO);
    expect(after['silent_try']).toBeUndefined();
  });
});

describe('a silent sign-in that gives no new session', () => {
  it.each([
    ['a page that waits for a person', { ...noTeamsToken('sso_timeout'), needsPerson: true as const }, 'sign_in_needs_person', true],
    ['a page with no token', noTeamsToken('sso_timeout'), 'sign_in_not_renewed', false],
    ['no network', noTeamsToken('navigation_failed'), 'sign_in_not_renewed', false],
    ['a browser that is too slow', noTeamsToken('launch_timeout'), 'browser_launch_timeout', false],
    ['a computer with no screen', new Error('Missing X server or $DISPLAY'), 'sign_in_not_renewed', false],
    ['a sign-in with no refresh token', signedIn(null), 'sign_in_not_renewed', false],
  ])('after %s, says why and writes the try in the cache', async (_name, result, code, needsPerson) => {
    const fs = cacheOf();
    const keepAlive = keepAliveOf({ browser: browserThatGives(result), fs });
    expect(await keepAlive.signInSilently()).toMatchObject({ ok: false, error: { type: 'auth_failed', code } });
    const lastTry = await keepAlive.lastFailedTry();
    expect(lastTry?.needsPerson).toBe(needsPerson);
    expect(lastTry?.secondsAgo).toBeLessThan(5);
    expect((await cached(fs))['refresh_token']).toBe('the-old-refresh-token');
  });

  it('names the sign-in that opens a window also while the session is good', async () => {
    const result = await keepAliveOf({ browser: browserThatGives({ ...noTeamsToken('sso_timeout'), needsPerson: true }) }).signInSilently();
    expect(result).toMatchObject({ error: { message: expect.stringContaining('`{auth-bin} login --renew`') } });
  });

  it('names the reason of a browser that does not open', async () => {
    const result = await keepAliveOf({ browser: browserThatGives(new Error('Missing X server')) }).signInSilently();
    expect(result).toMatchObject({ error: { message: expect.stringContaining('Missing X server') } });
  });

  it('makes no cache for a sign-in that a logout removed meanwhile', async () => {
    const fs = cacheOf();
    const browser: BrowserAuth = {
      ...browserThatGives(noTeamsToken('sso_timeout')),
      acquireBothTokens: async () => (await fs.deleteIfExists(CACHE_PATH), noTeamsToken('sso_timeout')),
    };
    expect(await keepAliveOf({ browser, fs }).signInSilently()).toMatchObject({ ok: false });
    expect(await fs.exists(CACHE_PATH)).toEqual({ ok: true, value: false });
  });
});

describe('two processes that renew at the same time', () => {
  // The other process ends its work while this one waits for the lock.
  const after = (change: () => void): TokenCacheLock => ({
    withLock: async (_purpose, _budget, task) => {
      change();
      return ok(await task());
    },
  });

  it('the second one opens no window when the first one started a new session', async () => {
    const fs = cacheOf();
    const browser = browserThatGives(signedIn('new'));
    const renewed = after(() => fs.seed(CACHE_PATH, JSON.stringify({ access_token: graphToken(), refresh_token: 'theirs', signed_in_at: now() })));
    expect(await keepAliveOf({ browser, fs, lock: renewed }).signInSilently()).toEqual({ ok: true, value: undefined });
    expect(browser.captures).toEqual([]);
  });

  it.each([
    [true, 'sign_in_needs_person'],
    [false, 'sign_in_not_renewed'],
  ])('the second one opens no window when the first one failed (a person is needed: %p)', async (needs_person, code) => {
    const fs = cacheOf();
    const browser = browserThatGives(signedIn('new'));
    const failed = after(() =>
      fs.seed(CACHE_PATH, JSON.stringify({ access_token: graphToken(), refresh_token: 'r', signed_in_at: A_DAY_AGO, silent_try: { at: now(), needs_person } }))
    );
    expect(await keepAliveOf({ browser, fs, lock: failed }).signInSilently()).toMatchObject({ ok: false, error: { code } });
    expect(browser.captures).toEqual([]);
  });
});

describe('the look at the session before a silent sign-in', () => {
  it('refreshes the basic token over the network, and never opens a browser when Entra refuses it', async () => {
    const browser = browserThatGives(signedIn('new'));
    const fs = cacheOf({ access_token: graphToken(1), expires_on: 1 });
    expect(await keepAliveOf({ browser, fs }).refreshBasic()).toMatchObject({ ok: false, error: { code: 'not_authenticated', cause: 'session_ended' } });
    expect(browser.captures).toEqual([]);
  });

  it('gives the cached token while it is good', async () => {
    expect((await keepAliveOf({}).refreshBasic()).ok).toBe(true);
  });

  it('says not signed in when the cache holds nothing to refresh', async () => {
    expect(await keepAliveOf({ fs: createFileSystemFake() }).refreshBasic()).toMatchObject({ ok: false, error: { code: 'not_authenticated' } });
  });

  it('knows no failed try in a cache that holds none', async () => {
    expect(await keepAliveOf({}).lastFailedTry()).toBeUndefined();
  });
});

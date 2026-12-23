import { homedir } from 'node:os';
import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { AtomicFileWrites, FileSystem } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { execute } from '../use-cases/commands/keep-alive.ts';
import type { KeepAlive, SessionEnd, SilentRequest } from '../use-cases/ports/auth-session.ts';
import type { AuthLadder, FetchFn } from './auth.ts';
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
const MISSED_ALL = noTeamsToken('sso_timeout');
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
// Microsoft is reachable and refuses each refresh token.
const DISCOVERY = JSON.stringify({ issuer: 'https://login.microsoftonline.com/{tenantid}/v2.0' });
const reachable: FetchFn = async (url) =>
  url.includes('/.well-known/') ? new Response(DISCOVERY) : new Response(JSON.stringify({ error: 'invalid_grant', error_description: 'AADSTS70043: ended' }), { status: 400 });
const refusing = reachable;

// The pause rule of the use case has its own tests: here no pause holds a try back.
const OLD_SESSION: SessionEnd = { endsAt: new Date((A_DAY_AGO + 86_400) * 1000).toISOString(), endsInSeconds: 0 };
const noPause: SilentRequest = { judged: OLD_SESSION, pauseAfter: () => undefined };
type Setup = { readonly browser?: BrowserAuth; readonly fs?: FileSystem & AtomicFileWrites; readonly lock?: TokenCacheLock; readonly fetchFn?: FetchFn };
const keepAliveOf = ({ browser = browserThatGives(signedIn('new')), fs = cacheOf(), lock = freeLock, fetchFn = refusing }: Setup): KeepAlive => {
  const manager = createAuthManagerFromApi(browser, CACHE_PATH, '/virtual/profile', createLoggerFake(), fs, true, undefined, true, true, fetchFn, lock);
  if (manager.keepAlive === undefined) throw new Error('the manager has no keep-alive');
  return manager.keepAlive;
};

describe('a silent sign-in that Microsoft accepts', () => {
  it('runs one short capture with the cookies kept, and starts a new session', async () => {
    const browser = browserThatGives(signedIn('the-new-refresh-token'));
    const fs = cacheOf({ silent_try: { at: A_DAY_AGO, needs_person: true } });
    expect(await keepAliveOf({ browser, fs }).signInSilently(noPause)).toEqual({ ok: true, value: undefined });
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
    expect(await keepAlive.signInSilently(noPause)).toMatchObject({ ok: false, error: { type: 'auth_failed', code } });
    const lastTry = await keepAlive.lastFailedTry();
    expect(lastTry?.needsPerson).toBe(needsPerson);
    expect(lastTry?.secondsAgo).toBeLessThan(5);
    expect((await cached(fs))['refresh_token']).toBe('the-old-refresh-token');
  });

  it('writes the pause before the window opens, so that a killed process leaves it too', async () => {
    const fs = cacheOf();
    let pause: unknown;
    const browser: BrowserAuth = {
      ...browserThatGives(MISSED_ALL),
      acquireBothTokens: async () => {
        pause = (await cached(fs))['silent_try'];
        return MISSED_ALL;
      },
    };
    await keepAliveOf({ browser, fs }).signInSilently(noPause);
    expect(pause).toEqual({ at: expect.any(Number), needs_person: false, failures: 1, started: true });
    expect(await cached(fs)).toMatchObject({ silent_try: { started: false } });
  });

  it('opens no window when the pause cannot be saved', async () => {
    const fs = cacheOf();
    const browser = browserThatGives(signedIn('new'));
    const readOnly = { ...fs, writeTextAtomic: async () => err({ type: 'io_failed' as const, message: 'read-only disk' }) };
    expect(await keepAliveOf({ browser, fs: readOnly }).signInSilently(noPause)).toMatchObject({ ok: false, error: { code: 'token_cache_unwritable' } });
    expect(browser.captures).toEqual([]);
  });

  it('counts the failed tries, so that the pause can grow', async () => {
    const keepAlive = keepAliveOf({ browser: browserThatGives(MISSED_ALL) });
    await keepAlive.signInSilently(noPause);
    await keepAlive.signInSilently(noPause);
    expect(await keepAlive.lastFailedTry()).toMatchObject({ failures: 2 });
  });

  it('marks a person page that is not of Microsoft as doubtful one time: a second one is taken as true', async () => {
    const fs = cacheOf();
    const keepAlive = keepAliveOf({ browser: browserThatGives({ ...MISSED_ALL, needsPerson: true, doubtfulPage: true }), fs });
    expect(await keepAlive.signInSilently(noPause)).toMatchObject({ error: { code: 'sign_in_needs_person' } });
    expect(await keepAlive.lastFailedTry()).toMatchObject({ needsPerson: true, doubtful: true });
    await keepAlive.signInSilently(noPause);
    expect(await keepAlive.lastFailedTry()).toMatchObject({ needsPerson: true, doubtful: false });
  });

  it('does not doubt the sign-in page of Microsoft', async () => {
    const keepAlive = keepAliveOf({ browser: browserThatGives({ ...MISSED_ALL, needsPerson: true }) });
    await keepAlive.signInSilently(noPause);
    expect(await keepAlive.lastFailedTry()).toMatchObject({ needsPerson: true, doubtful: false });
  });

  it('tells a browser that did not start in time by its code, and names no other setting', async () => {
    const result = await keepAliveOf({ browser: browserThatGives(noTeamsToken('launch_timeout')) }).signInSilently(noPause);
    expect(result).toMatchObject({ error: { code: 'browser_launch_timeout', message: expect.stringContaining('did not start in time') } });
    expect(result).toMatchObject({ error: { message: expect.not.stringContaining('ASKMARCEL_LAUNCH_TIMEOUT_MS') } });
  });

  it('names the sign-in that opens a window also while the session is good', async () => {
    const result = await keepAliveOf({ browser: browserThatGives({ ...noTeamsToken('sso_timeout'), needsPerson: true }) }).signInSilently(noPause);
    expect(result).toMatchObject({ error: { message: expect.stringContaining('`{auth-bin} login --renew`') } });
  });

  it('names the reason of a browser that does not open', async () => {
    const result = await keepAliveOf({ browser: browserThatGives(new Error('Missing X server')) }).signInSilently(noPause);
    expect(result).toMatchObject({ error: { message: expect.stringContaining('Missing X server') } });
  });

  // The message goes into the output of a job and into files that others read.
  it.each([
    [
      'Playwright gives the log of the browser',
      `browserType.launchPersistentContext: Target page, context or browser has been closed\nBrowser logs:\n<launching> /usr/bin/chrome --user-data-dir=${homedir()}/.ask-marcel/browser-profile\n[err] Missing X server or $DISPLAY`,
      'Missing X server',
    ],
    ['no browser is installed', `browserType.launchPersistentContext: Executable doesn't exist at ${homedir()}/.cache/ms-playwright/chrome`, 'no browser is installed'],
    ['another reason names a folder', `cannot use ${homedir()}/.ask-marcel/browser-profile: it is in use\nBrowser logs: --user-data-dir`, 'it is in use'],
  ])('keeps the folders of the computer out of the message when %s', async (_name, thrown, reason) => {
    const result = await keepAliveOf({ browser: browserThatGives(new Error(thrown)) }).signInSilently(noPause);
    const message = !result.ok && result.error.type === 'auth_failed' ? result.error.message : '';
    expect(message).toContain(reason);
    expect(message).not.toContain(homedir());
    expect(message).not.toContain('--user-data-dir');
    expect(message).not.toContain('ms-playwright');
  });

  it('writes the home folder as ~ when the token cache cannot be saved', async () => {
    const readOnly = { ...cacheOf(), writeTextAtomic: async () => err({ type: 'io_failed' as const, message: `EACCES: open '${homedir()}/.ask-marcel/token-cache.json'` }) };
    expect(await keepAliveOf({ fs: readOnly }).signInSilently(noPause)).toMatchObject({ error: { message: expect.stringContaining("open '~/.ask-marcel/token-cache.json'") } });
  });

  it('makes no cache for a sign-in that a logout removed meanwhile', async () => {
    const fs = cacheOf();
    const browser: BrowserAuth = {
      ...browserThatGives(noTeamsToken('sso_timeout')),
      acquireBothTokens: async () => (await fs.deleteIfExists(CACHE_PATH), noTeamsToken('sso_timeout')),
    };
    expect(await keepAliveOf({ browser, fs }).signInSilently(noPause)).toMatchObject({ ok: false });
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
    expect(await keepAliveOf({ browser, fs, lock: renewed }).signInSilently(noPause)).toEqual({ ok: true, value: undefined });
    expect(browser.captures).toEqual([]);
  });

  it('the second one opens no window, and says no success, when a logout ended the wait', async () => {
    const fs = cacheOf();
    const browser = browserThatGives(signedIn('new'));
    const lock: TokenCacheLock = { withLock: async (_purpose, _budget, task) => (await fs.deleteIfExists(CACHE_PATH), ok(await task())) };
    expect(await keepAliveOf({ browser, fs, lock }).signInSilently(noPause)).toMatchObject({ ok: false, error: { code: 'sign_in_needs_person' } });
    expect(browser.captures).toEqual([]);
  });

  it('says that nobody is signed in after a logout, also with a cache of an older version', async () => {
    const fs = cacheOf({ signed_in_at: undefined });
    const browser = browserThatGives(signedIn('new'));
    const lock: TokenCacheLock = { withLock: async (_purpose, _budget, task) => (await fs.deleteIfExists(CACHE_PATH), ok(await task())) };
    const result = await keepAliveOf({ browser, fs, lock }).signInSilently({ ...noPause, judged: undefined });
    expect(result).toMatchObject({ ok: false, error: { code: 'sign_in_needs_person', message: expect.stringContaining('Nobody is signed in') } });
    expect(browser.captures).toEqual([]);
  });

  it('the second one opens its window when the other sign-in left no time of its start', async () => {
    const fs = cacheOf();
    const browser = browserThatGives(signedIn('new'));
    const other = after(() => fs.seed(CACHE_PATH, JSON.stringify({ access_token: graphToken(), expires_on: now() + 3600, refresh_token: '' })));
    expect(await keepAliveOf({ browser, fs, lock: other }).signInSilently(noPause)).toEqual({ ok: true, value: undefined });
    expect(browser.captures).toHaveLength(1);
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
    // The rule of the pause gets the record as it is when the turn comes.
    const pauseAfter: SilentRequest['pauseAfter'] = (last) =>
      err({ type: 'auth_failed', message: 'paused', code: last?.needsPerson === true ? 'sign_in_needs_person' : 'sign_in_not_renewed' });
    expect(await keepAliveOf({ browser, fs, lock: failed }).signInSilently({ ...noPause, pauseAfter })).toMatchObject({ ok: false, error: { code } });
    expect(browser.captures).toEqual([]);
  });
});

describe('two processes that find an old basic token in the morning', () => {
  // One process at a time, in the order in which they ask.
  const oneAtATime = (): TokenCacheLock => {
    let last: Promise<unknown> = Promise.resolve();
    return {
      withLock: async (_purpose, _budget, task) => {
        const turn = last.then(task);
        last = turn.catch(() => undefined);
        return ok(await turn);
      },
    };
  };

  it('open one window: the second one looks at the session again after its wait', async () => {
    const fs = cacheOf({ access_token: graphToken(1), expires_on: 1 });
    const lock = oneAtATime();
    const processWith = (browser: BrowserAuth): AuthLadder =>
      createAuthManagerFromApi(browser, CACHE_PATH, '/virtual/profile', createLoggerFake(), fs, true, undefined, true, true, refusing, lock);
    const secondBrowser = browserThatGives(signedIn('new'));
    let second: ReturnType<typeof execute> | undefined;
    const firstBrowser: BrowserAuth = {
      ...browserThatGives(signedIn('new')),
      acquireBothTokens: async () => {
        // The window of the first process is open when the second process starts.
        second = execute(processWith(secondBrowser));
        await new Promise((resolve) => setTimeout(resolve, 20));
        return signedIn('new');
      },
    };
    expect(await execute(processWith(firstBrowser))).toMatchObject({ ok: true, value: { renewed: true } });
    expect(await second).toMatchObject({ ok: true, value: { renewed: false } });
    expect(secondBrowser.captures).toEqual([]);
  });

  it.each([
    ['gave a new session', signedIn('new'), { ok: true }],
    ['failed', noTeamsToken('sso_timeout'), { ok: false, error: { code: 'sign_in_not_renewed' } }],
  ])('the second one, with a good basic token, waits for the open window and opens none when that window %s', async (_name, result, outcome) => {
    const fs = cacheOf();
    const lock = oneAtATime();
    const processWith = (browser: BrowserAuth): AuthLadder =>
      createAuthManagerFromApi(browser, CACHE_PATH, '/virtual/profile', createLoggerFake(), fs, true, undefined, true, true, reachable, lock);
    const secondBrowser = browserThatGives(signedIn('new'));
    let second: ReturnType<typeof execute> | undefined;
    let answeredEarly = false;
    let notedAt: Promise<void> | undefined;
    const firstBrowser: BrowserAuth = {
      ...browserThatGives(result),
      acquireBothTokens: async () => {
        second = execute(processWith(secondBrowser));
        const noted = async (): Promise<void> => {
          await second;
          answeredEarly = true;
        };
        notedAt = noted();
        await new Promise((resolve) => setTimeout(resolve, 20));
        expect(answeredEarly).toBe(false);
        return result;
      },
    };
    await execute(processWith(firstBrowser));
    expect(await second).toMatchObject(outcome);
    await notedAt;
    expect(secondBrowser.captures).toEqual([]);
  });
});

describe('the look at the session before a silent sign-in', () => {
  const old = { access_token: graphToken(1), expires_on: 1 };
  const answering = (status: number, body: string): FetchFn => {
    const answer: FetchFn = async () => new Response(body, { status });
    return answer;
  };

  it.each([
    ['there is no network', async () => Promise.reject(new Error('no network'))],
    ['Entra is not available', answering(503, 'Service Unavailable')],
    ['Entra asks to wait', answering(429, JSON.stringify({ error: 'temporarily_unavailable' }))],
    ['a page of a network stands between', answering(400, '<html>Sign in to this network</html>')],
    ['a proxy answers with its own page', answering(200, '<html>')],
  ] satisfies ReadonlyArray<[string, FetchFn]>)('does not say that the session ended when %s', async (_name, fetchFn) => {
    expect(await keepAliveOf({ fs: cacheOf(old), fetchFn }).refreshBasic()).toMatchObject({ ok: false, error: { code: 'sign_in_not_renewed' } });
  });

  it.each(['invalid_grant', 'interaction_required'])('says it when Entra refuses the refresh token with %s', async (error) => {
    expect(await keepAliveOf({ fs: cacheOf(old), fetchFn: answering(400, JSON.stringify({ error })) }).refreshBasic()).toMatchObject({ error: { code: 'not_authenticated' } });
  });

  it('refreshes the basic token over the network, and never opens a browser when Entra refuses it', async () => {
    const browser = browserThatGives(signedIn('new'));
    const fs = cacheOf({ access_token: graphToken(1), expires_on: 1 });
    expect(await keepAliveOf({ browser, fs }).refreshBasic()).toMatchObject({ ok: false, error: { code: 'not_authenticated', cause: 'session_ended' } });
    expect(browser.captures).toEqual([]);
  });

  it('asks for the public page of the Microsoft sign-in, with nothing of the user in it', async () => {
    const asked: Array<readonly [string, RequestInit | undefined]> = [];
    const fetchFn: FetchFn = async (url, init) => (asked.push([url, init]), new Response(DISCOVERY));
    expect(await keepAliveOf({ fetchFn }).canReachMicrosoft()).toBe(true);
    expect(asked).toEqual([['https://login.microsoftonline.com/common/v2.0/.well-known/openid-configuration', { signal: expect.any(AbortSignal) }]]);
  });

  it('waits 10 s at most for that page', async () => {
    const limits: number[] = [];
    const realTimeout = AbortSignal.timeout;
    AbortSignal.timeout = (ms) => (limits.push(ms), realTimeout.call(AbortSignal, 1));
    // It never answers, and ends only when its limit stops it.
    const silentPage: FetchFn = async (_url, init) =>
      new Promise((_resolve, reject) => {
        init?.signal?.addEventListener('abort', () => reject(new Error('stopped by the limit')));
      });
    try {
      expect(await keepAliveOf({ fetchFn: silentPage }).canReachMicrosoft()).toBe(false);
    } finally {
      AbortSignal.timeout = realTimeout;
    }
    expect(limits).toEqual([10_000]);
  });

  it.each([
    ['there is no network', async () => Promise.reject(new Error('no network'))],
    ['the service is down', answering(503, DISCOVERY)],
    ['a hotel network answers with its page', answering(200, '<html>Welcome</html>')],
    ['a hotel network answers with its own data', answering(200, JSON.stringify({ issuer: 'https://portal.hotel.example' }))],
    ['the answer is empty data', answering(200, 'null')],
  ] satisfies ReadonlyArray<[string, FetchFn]>)('cannot reach Microsoft when %s', async (_name, fetchFn) => {
    expect(await keepAliveOf({ fetchFn }).canReachMicrosoft()).toBe(false);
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

  it.each([null, 'soon', 12, [], {}, { at: 'now', needs_person: true }, { at: A_DAY_AGO, needs_person: 'yes' }])(
    'reads %p in the place of a failed try as no try, and still renews',
    async (silent_try) => {
      const keepAlive = keepAliveOf({ fs: cacheOf({ silent_try }) });
      expect(await keepAlive.lastFailedTry()).toBeUndefined();
      expect((await keepAlive.signInSilently(noPause)).ok).toBe(true);
    }
  );

  it.each([undefined, 'many', 0, 1.5])('counts one failure when the record holds the count %p', async (failures) => {
    const fs = cacheOf({ silent_try: { at: A_DAY_AGO, needs_person: true, failures } });
    expect(await keepAliveOf({ fs }).lastFailedTry()).toMatchObject({ needsPerson: true, failures: 1 });
  });
});

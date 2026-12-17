import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { AuthLadder } from '../infra/auth.ts';
import { createAuthManagerFromApi } from '../infra/auth-browser.ts';
import type { BrowserAuthApi, ContextLike, PageLike, RequestLike } from '../infra/browser-auth.ts';
import { createBrowserAuthFromApi } from '../infra/browser-auth.ts';
import { execute as login } from '../use-cases/commands/login.ts';

// The whole sign-in (login, the token ladder and the browser capture) on a fake
// browser. When the browser started too slowly, a plain `login` ran the forced
// sign-in next, and that deleted the 90-day "Stay signed in" cookie. Then each
// later run with no person near it failed, because a password was necessary.

const CACHE = '/virtual/cache.json';
const PROFILE = '/virtual/browser-profile';
const COOKIES = `${PROFILE}/Default/Cookies`;
const GRAPH = 'https://graph.microsoft.com';

const inAnHour = (): number => Math.floor(Date.now() / 1000) + 3600;
const tokenFor = (aud: string, claims: Record<string, unknown> = {}): string => unsignedJwt({ exp: inAnHour(), aud, oid: 'user-a', tid: 'tenant-a', ...claims });

const withCookies = (): FileSystemFake => {
  const fs = createFileSystemFake();
  fs.seed(COOKIES, 'the 90-day cookie');
  return fs;
};

// Signed in, and every token is good but the elevated one, which has lapsed.
const elevatedLapsed = (): FileSystemFake => {
  const fs = withCookies();
  const exp = inAnHour();
  const basic = { access_token: tokenFor(GRAPH), expires_on: exp, refresh_token: 'the-refresh-token' };
  const chat = { chatsvcagg_access_token: tokenFor('https://chatsvcagg.teams.microsoft.com'), chatsvcagg_expires_on: exp };
  const history = { ic3_access_token: tokenFor('https://ic3.teams.office.com'), ic3_expires_on: exp };
  fs.seed(CACHE, JSON.stringify({ ...basic, ...chat, ...history }));
  return fs;
};

type BrowserOptions = { readonly startsTooSlowly?: boolean; readonly failsNavigation?: boolean; readonly givesElevated?: boolean };
type FakeBrowser = { readonly api: BrowserAuthApi; readonly cleared: string[]; readonly startCount: () => number };

const elevatedRequest = (): RequestLike => {
  const token = tokenFor(GRAPH, { appid: 'c0ab8ce9-e9a0-42e7-b064-33d422df41f1' });
  return { url: () => `${GRAPH}/v1.0/me`, headers: () => ({ authorization: `Bearer ${token}` }) };
};

const pageOf = (options: BrowserOptions): PageLike => {
  const listeners: Array<(request: RequestLike) => void> = [];
  let current = 'about:blank';
  return {
    on: (event: 'request' | 'response', handler: unknown) => {
      if (event === 'request') listeners.push(handler as (request: RequestLike) => void);
    },
    goto: async (url) => {
      current = url;
      if (options.failsNavigation === true) throw new Error('net::ERR_TIMED_OUT');
      if (options.givesElevated === true) for (const listener of listeners) listener(elevatedRequest());
    },
    url: () => current,
    evaluate: async () => undefined,
    close: async () => undefined,
  };
};

// Its profile is signed in. Only the first start can be too slow: the next one
// is quick, as on a computer that has the browser in its memory by then.
const browserWith = (options: BrowserOptions): FakeBrowser => {
  const cleared: string[] = [];
  let starts = 0;
  const context: ContextLike = {
    newPage: async () => pageOf(options),
    clearCookies: async () => {
      cleared.push('cookies');
    },
    close: async () => undefined,
  };
  const launchPersistentContext = (): Promise<ContextLike> => {
    starts += 1;
    return options.startsTooSlowly === true && starts === 1 ? new Promise(() => undefined) : Promise.resolve(context);
  };
  return { api: { launchPersistentContext }, cleared, startCount: () => starts };
};

const sessionOn = (browser: FakeBrowser, fs: FileSystemFake): AuthLadder => {
  const logger = createLoggerFake();
  const capture = createBrowserAuthFromApi(browser.api, {
    logger,
    fs,
    profileDir: PROFILE,
    initialSettleMs: 1,
    postReloginSettleMs: 1,
    pollIntervalMs: 1,
    pollDeadlineMs: 20,
    elevatedRecaptureTimeoutMs: 5,
    elevatedPreferenceGraceMs: 1,
    elevatedLaunchTimeoutMs: 20,
  });
  const noNetwork = async (): Promise<Response> => new Response('{}', { status: 400 });
  return createAuthManagerFromApi(capture, CACHE, PROFILE, logger, fs, true, undefined, true, true, noNetwork);
};

const savedSession = async (fs: FileSystemFake): Promise<unknown> => ({ cache: await fs.readJson(CACHE), cookies: fs.has(COOKIES) });

describe('a login whose browser starts too slowly', () => {
  it.each([
    ['a plain login with a lapsed elevated token', elevatedLapsed, {}],
    ['a plain login with no session', withCookies, {}],
    ['login --renew', elevatedLapsed, { renew: true }],
    ['login --force', elevatedLapsed, { force: true }],
  ] as const)('%s keeps the cookies, the profile and the tokens, and says why it failed', async (_name, seeded, options) => {
    const fs = seeded();
    const before = await savedSession(fs);
    const browser = browserWith({ startsTooSlowly: true });

    const result = await login(sessionOn(browser, fs), options);

    expect(result).toMatchObject({ ok: false, error: { type: 'auth_failed', code: 'browser_launch_timeout' } });
    expect(browser.cleared).toEqual([]);
    expect(browser.startCount()).toBe(1);
    expect(await savedSession(fs)).toEqual(before);
  });

  it('leaves a sign-in that the next run uses with no password', async () => {
    const fs = elevatedLapsed();
    await login(sessionOn(browserWith({ startsTooSlowly: true }), fs));
    const browser = browserWith({ givesElevated: true });

    const nextRun = sessionOn(browser, fs);
    const result = await login(nextRun);

    expect(result.ok).toBe(true);
    expect((await nextRun.getCachedElevatedInfo?.())?.available).toBe(true);
    expect(browser.cleared).toEqual([]);
  });
});

describe('a plain login whose elevated capture fails for another reason', () => {
  it.each([
    ['the page does not load', { failsNavigation: true }],
    ['the page gives no token', {}],
  ] as const)('keeps the cookies when %s', async (_name, options) => {
    const browser = browserWith(options);
    await login(sessionOn(browser, elevatedLapsed()));
    expect(browser.cleared).toEqual([]);
  });
});

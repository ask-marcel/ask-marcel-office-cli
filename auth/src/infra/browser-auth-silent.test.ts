import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { BothTokensResult, BrowserAuthApi, BrowserAuthConfig, PageLike, ResponseLike } from './browser-auth.ts';
import { createBrowserAuthFromApi, silentTimings } from './browser-auth.ts';
import { MAX_HOLD_MS } from './token-cache-lock.ts';

// A silent sign-in: a program renews the session, and nobody is there to type.
// It never waits the 5 minutes that a person gets. At its short limit, the page
// tells why no token came: a page of a sign-in host waits for a person.

const TEAMS = 'https://teams.cloud.microsoft/';
const SILENT = { skipCacheProbe: true, keepCookies: true, silent: true };
const A_PERSON_WAITS_MS = 60_000;

const grant: ResponseLike = {
  url: () => 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
  headers: () => ({ 'content-type': 'application/json' }),
  text: async () =>
    JSON.stringify({ access_token: unsignedJwt({ exp: Math.floor(Date.now() / 1000) + 3600, aud: 'https://graph.microsoft.com' }), refresh_token: 'the-new-refresh-token' }),
};

const NEVER = new Promise<never>(() => {});

// `throughMicrosoft`: a page of the Microsoft sign-in answered before the page came to rest.
type Landing = {
  readonly landsOn: string;
  readonly offline?: boolean;
  readonly givesToken?: boolean;
  readonly throughMicrosoft?: boolean;
  readonly own?: Partial<PageLike>;
  readonly launchMs?: number;
  readonly newPageMs?: number;
  readonly neverCloses?: boolean;
  readonly closeFails?: boolean;
  readonly closeMs?: number;
};
const signInPage: ResponseLike = { url: () => 'https://login.microsoftonline.com/common/oauth2/authorize', headers: () => ({ 'content-type': 'text/html' }), text: async () => '' };
type FakeBrowser = { readonly api: BrowserAuthApi; readonly closed: string[]; readonly closeEnded: string[]; readonly launchLimits: Array<number | undefined> };

const browserThat = ({
  landsOn,
  offline = false,
  givesToken = false,
  throughMicrosoft = false,
  own = {},
  launchMs = 0,
  newPageMs = 0,
  neverCloses = false,
  closeFails = false,
  closeMs = 0,
}: Landing): FakeBrowser => {
  const closed: string[] = [];
  const closeEnded: string[] = [];
  const launchLimits: Array<number | undefined> = [];
  const handlers: Array<(r: ResponseLike) => void> = [];
  const page: PageLike = {
    on: (event, handler) => {
      if (event === 'response') handlers.push(handler);
    },
    goto: async () => {
      if (offline) throw new Error('net::ERR_INTERNET_DISCONNECTED');
      if (throughMicrosoft) for (const handler of handlers) handler(signInPage);
      if (givesToken) for (const handler of handlers) handler(grant);
    },
    url: () => landsOn,
    evaluate: async () => {},
    close: async () => {},
    ...own,
  };
  const context = {
    newPage: async () => {
      if (newPageMs > 0) await new Promise((resolve) => setTimeout(resolve, newPageMs));
      return page;
    },
    clearCookies: async () => {},
    close: async () => {
      closed.push('browser');
      if (neverCloses) await NEVER;
      if (closeFails) throw new Error('the browser is gone');
      if (closeMs > 0) await new Promise((resolve) => setTimeout(resolve, closeMs));
      closeEnded.push('browser');
    },
  };
  const launchPersistentContext: BrowserAuthApi['launchPersistentContext'] = async (_profile, options) => {
    launchLimits.push(options.timeout);
    if (launchMs > 0) await new Promise((resolve) => setTimeout(resolve, launchMs));
    return context;
  };
  return { api: { launchPersistentContext }, closed, closeEnded, launchLimits };
};

const config = (progress: string[], own: Partial<BrowserAuthConfig> = {}): BrowserAuthConfig => ({
  logger: createLoggerFake(),
  fs: createFileSystemFake(),
  profileDir: '/virtual/profile',
  initialSettleMs: 1,
  postReloginSettleMs: 1,
  pollIntervalMs: 1,
  pollDeadlineMs: A_PERSON_WAITS_MS,
  silentPollDeadlineMs: 20,
  silentLimitMs: A_PERSON_WAITS_MS,
  silentCloseLimitMs: 10,
  navigationTimeoutMs: 100,
  elevatedRecaptureTimeoutMs: 5,
  elevatedPreferenceGraceMs: 1,
  elevatedLaunchTimeoutMs: 200,
  onProgress: (line) => progress.push(line),
  ...own,
});

const silentSignInOn = (browser: FakeBrowser, progress: string[] = [], own: Partial<BrowserAuthConfig> = {}): Promise<BothTokensResult> =>
  createBrowserAuthFromApi(browser.api, config(progress, own)).acquireBothTokens(TEAMS, SILENT);

describe('a silent sign-in, with nobody there to type', () => {
  it('captures the tokens when the kept cookies are good', async () => {
    const result = await silentSignInOn(browserThat({ landsOn: 'https://login.microsoftonline.com/common/oauth2/authorize', givesToken: true }));
    expect(result.teams?.refreshToken).toBe('the-new-refresh-token');
    expect(result.needsPerson).toBeUndefined();
  });

  it.each([
    ['the sign-in page of Microsoft', 'https://login.microsoftonline.com/common/oauth2/authorize', false],
    ['the sign-in page of the organization', 'https://adfs.contoso.com/adfs/ls', true],
    ['a host that only starts like Teams', 'https://teams.cloud.microsoft.contoso.com/', true],
  ])('stops at its short limit on %s, closes the window and says that a person is needed', async (_name, landsOn, throughMicrosoft) => {
    const browser = browserThat({ landsOn, throughMicrosoft });
    const result = await silentSignInOn(browser);
    expect(result.teams).toBeNull();
    expect(result.needsPerson).toBe(true);
    // A page that is not of Microsoft can be another page than the sign-in.
    expect(result.doubtfulPage).toBe(throughMicrosoft ? true : undefined);
    expect(browser.closed).toEqual(['browser']);
  });

  it.each([
    ['Teams, with no token in time', TEAMS],
    ['the old host of Teams', 'https://teams.microsoft.com/v2/'],
    ['an error page of the browser', 'chrome-error://chromewebdata/'],
    ['the page of a hotel network, with no answer of Microsoft before it', 'https://portal.hotel.example/welcome'],
    ['a host that only starts like the sign-in of Microsoft', 'https://login.microsoftonline.com.portal.example/'],
  ])('says nothing about a person when the page is %s', async (_name, landsOn) => {
    const result = await silentSignInOn(browserThat({ landsOn }));
    expect(result.teams).toBeNull();
    expect(result.needsPerson).toBeUndefined();
  });

  it('closes the window at once when the page does not load, with no wait for its limit', async () => {
    const browser = browserThat({ landsOn: 'https://login.microsoftonline.com/', offline: true });
    const result = await silentSignInOn(browser, [], { silentPollDeadlineMs: A_PERSON_WAITS_MS });
    expect(result).toMatchObject({ teams: null, elevated: { ok: false, reason: 'navigation_failed' } });
    expect(result.needsPerson).toBeUndefined();
    expect(browser.closed).toEqual(['browser']);
  });

  it('tells a person who sees the window to type nothing in it', async () => {
    const progress: string[] = [];
    await silentSignInOn(browserThat({ landsOn: TEAMS }), progress);
    expect(progress).toContain('Ask Marcel renews your Microsoft sign-in. A browser window opens and closes by itself: do not type in it.');
    expect(progress.filter((line) => line.includes('complete it there'))).toEqual([]);
  });
});

describe('the limit of a whole silent sign-in', () => {
  const limited = { silentLimitMs: 30, silentPollDeadlineMs: A_PERSON_WAITS_MS };

  it.each([
    ['a page that never answers a script', { landsOn: TEAMS, own: { evaluate: async () => NEVER } }],
    ['a page that never loads', { landsOn: TEAMS, own: { goto: async () => NEVER } }],
    ['a page that does not close', { landsOn: TEAMS, own: { evaluate: async () => NEVER, close: async () => NEVER } }],
    ['a browser that does not answer its close', { landsOn: TEAMS, own: { evaluate: async () => NEVER }, neverCloses: true }],
    ['a browser that is gone before its close', { landsOn: TEAMS, own: { evaluate: async () => NEVER }, closeFails: true }],
  ] satisfies ReadonlyArray<[string, Landing]>)('ends the try and closes the browser at %s', async (_name, landing) => {
    const browser = browserThat(landing);
    const result = await silentSignInOn(browser, [], limited);
    expect(result).toMatchObject({ teams: null, elevated: { ok: false, reason: 'sso_timeout' } });
    expect(result.needsPerson).toBeUndefined();
    expect(browser.closed).toEqual(['browser']);
  });

  it('says that a person is needed when the limit ends a try on a page of the sign-in', async () => {
    const result = await silentSignInOn(browserThat({ landsOn: 'https://login.microsoftonline.com/' }), [], limited);
    expect(result.needsPerson).toBe(true);
  });

  it('keeps the new session when only a later page never answers', async () => {
    let pages = 0;
    const handlers: Array<(r: ResponseLike) => void> = [];
    const own: Partial<PageLike> = {
      on: (event: string, handler: unknown) => {
        if (event === 'response') handlers.push(handler as (r: ResponseLike) => void);
      },
      goto: async () => {
        pages += 1;
        if (pages > 1) await NEVER;
        for (const handler of handlers) handler(grant);
      },
    };
    const browser = browserThat({ landsOn: TEAMS, own });
    const result = await silentSignInOn(browser, [], limited);
    expect(result.teams?.refreshToken).toBe('the-new-refresh-token');
    expect(browser.closed).toEqual(['browser']);
  });

  it('closes a browser that starts only after the limit, and opens no page in it', async () => {
    let pages = 0;
    const own: Partial<PageLike> = { goto: async () => (pages += 1) };
    const browser = browserThat({ landsOn: TEAMS, launchMs: 50, own });
    expect(await silentSignInOn(browser, [], limited)).toMatchObject({ teams: null, elevated: { ok: false, reason: 'launch_timeout' } });
    await new Promise((resolve) => setTimeout(resolve, 60));
    expect(browser.closed).toEqual(['browser']);
    expect(pages).toBe(0);
  });

  it('closes the browser at the limit while its first page still opens', async () => {
    let pages = 0;
    const own: Partial<PageLike> = { goto: async () => (pages += 1) };
    const browser = browserThat({ landsOn: TEAMS, newPageMs: 100, own });
    await silentSignInOn(browser, [], limited);
    expect(browser.closed).toEqual(['browser']);
    await new Promise((resolve) => setTimeout(resolve, 120));
    expect(pages).toBe(0);
  });

  it('gives the start of the browser less than half of the limit, also when the computer is set to a longer time', async () => {
    const browser = browserThat({ landsOn: TEAMS, offline: true });
    await silentSignInOn(browser, [], { elevatedLaunchTimeoutMs: 600_000, silentLimitMs: 240_000 });
    expect(browser.launchLimits[0]).toBeLessThan(120_000);
    expect(browser.launchLimits[0]).toBeGreaterThan(100_000);
  });

  it('keeps a shorter start that the computer is set to', async () => {
    const browser = browserThat({ landsOn: TEAMS, offline: true });
    await silentSignInOn(browser, [], { elevatedLaunchTimeoutMs: 60_000, silentLimitMs: 240_000 });
    expect(browser.launchLimits[0]).toBeLessThanOrEqual(60_000);
    expect(browser.launchLimits[0]).toBeGreaterThan(50_000);
  });

  // The lock is free when the sign-in ends, so no browser may use the profile then.
  it.each([
    ['its first page did not open in time', { landsOn: TEAMS, newPageMs: 300, closeMs: 120 }, 100],
    ['its page did not load', { landsOn: TEAMS, offline: true, closeMs: 120 }, 60],
    ['it started too late', { landsOn: TEAMS, launchMs: 80, closeMs: 50 }, 100],
  ] satisfies ReadonlyArray<[string, Landing, number]>)('ends only after the close of a browser when %s', async (_name, landing, silentLimitMs) => {
    const browser = browserThat(landing);
    await silentSignInOn(browser, [], { silentLimitMs, silentCloseLimitMs: 2000 });
    expect(browser.closeEnded).toEqual(['browser']);
    expect(browser.closed).toEqual(['browser']);
  });

  it('keeps the longer start for a sign-in with a person at the window', async () => {
    const browser = browserThat({ landsOn: TEAMS, givesToken: true });
    await createBrowserAuthFromApi(browser.api, config([], { elevatedLaunchTimeoutMs: 600_000, silentLimitMs: 100 })).acquireBothTokens(TEAMS, { keepCookies: true });
    expect(browser.launchLimits[0]).toBeGreaterThan(500_000);
  });

  it('ends with its close before another process can take the lock', () => {
    const { silentLimitMs, silentCloseLimitMs } = silentTimings({});
    expect(silentLimitMs + silentCloseLimitMs).toBeLessThanOrEqual(MAX_HOLD_MS.browser - 60_000);
    // Playwright needs 30 s to kill a browser that does not close.
    expect(silentCloseLimitMs).toBeGreaterThan(30_000);
  });

  it('does nothing more after the limit', async () => {
    let looks = 0;
    const own: Partial<PageLike> = { url: () => ((looks += 1), 'https://login.microsoftonline.com/') };
    await silentSignInOn(browserThat({ landsOn: TEAMS, own }), [], limited);
    const atTheLimit = looks;
    await new Promise((resolve) => setTimeout(resolve, 100));
    expect(looks).toBe(atTheLimit);
  });

  it('does not hold a sign-in with a person at the window', async () => {
    const browser = browserThat({ landsOn: 'https://login.microsoftonline.com/' });
    const started = Date.now();
    await createBrowserAuthFromApi(browser.api, config([], { pollDeadlineMs: 300, silentLimitMs: 1 })).acquireBothTokens(TEAMS, { keepCookies: true });
    expect(Date.now() - started).toBeGreaterThanOrEqual(300);
  });
});

describe('a sign-in with a person at the window', () => {
  it('still waits the long limit on a sign-in page, and reports no person needed', async () => {
    const browser = browserThat({ landsOn: 'https://login.microsoftonline.com/' });
    const progress: string[] = [];
    const own = { pollDeadlineMs: 40, silentPollDeadlineMs: 1 };
    const started = Date.now();
    const result = await createBrowserAuthFromApi(browser.api, config(progress, own)).acquireBothTokens(TEAMS, { skipCacheProbe: true, keepCookies: true });
    expect(Date.now() - started).toBeGreaterThanOrEqual(40);
    expect(result.needsPerson).toBeUndefined();
    expect(progress.some((line) => line.includes('complete it there'))).toBe(true);
  });
});

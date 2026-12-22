import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { BothTokensResult, BrowserAuthApi, BrowserAuthConfig, PageLike, ResponseLike } from './browser-auth.ts';
import { createBrowserAuthFromApi } from './browser-auth.ts';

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

type Landing = { readonly landsOn: string; readonly offline?: boolean; readonly givesToken?: boolean };
type FakeBrowser = { readonly api: BrowserAuthApi; readonly closed: string[] };

const browserThat = ({ landsOn, offline = false, givesToken = false }: Landing): FakeBrowser => {
  const closed: string[] = [];
  const handlers: Array<(r: ResponseLike) => void> = [];
  const page: PageLike = {
    on: (event, handler) => {
      if (event === 'response') handlers.push(handler);
    },
    goto: async () => {
      if (offline) throw new Error('net::ERR_INTERNET_DISCONNECTED');
      if (givesToken) for (const handler of handlers) handler(grant);
    },
    url: () => landsOn,
    evaluate: async () => {},
    close: async () => {},
  };
  const context = {
    newPage: async () => page,
    clearCookies: async () => {},
    close: async () => {
      closed.push('browser');
    },
  };
  return { api: { launchPersistentContext: async () => context }, closed };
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
    ['the sign-in page of Microsoft', 'https://login.microsoftonline.com/common/oauth2/authorize'],
    ['the sign-in page of the organization', 'https://adfs.contoso.com/adfs/ls'],
    ['a host that only starts like Teams', 'https://teams.cloud.microsoft.contoso.com/'],
  ])('stops at its short limit on %s, closes the window and says that a person is needed', async (_name, landsOn) => {
    const browser = browserThat({ landsOn });
    const result = await silentSignInOn(browser);
    expect(result.teams).toBeNull();
    expect(result.needsPerson).toBe(true);
    expect(browser.closed).toEqual(['browser']);
  });

  it.each([
    ['Teams, with no token in time', TEAMS],
    ['the old host of Teams', 'https://teams.microsoft.com/v2/'],
    ['an error page of the browser', 'chrome-error://chromewebdata/'],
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

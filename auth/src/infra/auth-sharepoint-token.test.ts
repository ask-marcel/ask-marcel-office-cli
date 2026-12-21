import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import type { LoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { FetchFn } from './auth.ts';
import { createAuthLadder } from './auth.ts';

// The sharepoint tier: a token for one SharePoint host, redeemed from the
// shared refresh token with no browser, and cached under that host.

const CACHE_PATH = '/virtual/token-cache.json';
const ONEDRIVE = sharePointHostUnsafe('contoso-my.sharepoint.com');
const SITE = sharePointHostUnsafe('contoso.sharepoint.com');
const TENANT = '6f1e3a92-4b7c-4d51-9e2f-8a3b5c7d1e04';
const now = (): number => Math.floor(Date.now() / 1000);

const jwt = (claims: Record<string, unknown>): AccessToken => accessTokenUnsafe(unsignedJwt(claims));
const tokenFor = (aud: string, name: string): AccessToken => jwt({ exp: now() + 3600, aud, tid: TENANT, name });
const sharePointToken = (host: string, name: string): AccessToken => tokenFor(`https://${host}`, name);

// What one redemption sent to the token endpoint.
type Redemption = { readonly url: string; readonly scope: string | null; readonly clientId: string | null; readonly refreshToken: string | null; readonly origin: string | null };

// The token endpoint: answers each redemption with the next minted token and a
// rotated refresh token, and records what it was sent.
const tokenEndpoint = (minted: ReadonlyArray<string>): FetchFn & { readonly redemptions: Redemption[] } => {
  const redemptions: Redemption[] = [];
  const endpoint = async (url: string, init?: RequestInit): Promise<Response> => {
    const form = new URLSearchParams(String(init?.body));
    const origin = new Headers(init?.headers).get('origin');
    redemptions.push({ url, scope: form.get('scope'), clientId: form.get('client_id'), refreshToken: form.get('refresh_token'), origin });
    const accessToken = minted[redemptions.length - 1] ?? '';
    return new Response(JSON.stringify({ access_token: accessToken, expires_in: 3600, refresh_token: `rotated-${redemptions.length}` }), { status: 200 });
  };
  return Object.assign(endpoint, { redemptions });
};

// A token endpoint that no test of a cache hit may reach: its answer is no token.
const unreachable: FetchFn = async () => new Response('', { status: 599 });

const cacheHolding = (entries: Record<string, unknown>): FileSystemFake => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: '', expires_on: 0, refresh_token: 'the-refresh-token', ...entries }));
  return fs;
};

const ladderOn = (fs: FileSystemFake, fetchFn: FetchFn, logger: LoggerFake = createLoggerFake()): ReturnType<typeof createAuthLadder> =>
  createAuthLadder({ cachePath: CACHE_PATH, browserProfileDir: '/virtual/profile', logger, fs, interactive: false, fetchFn });

const cacheOf = (fs: FileSystemFake): Record<string, unknown> => JSON.parse(fs.snapshot(CACHE_PATH) ?? '{}') as Record<string, unknown>;

describe('the sharepoint tier hands out a token for one SharePoint host', () => {
  it('a fresh cached token for the host is handed out, and nothing is sent to the token endpoint', async () => {
    const cached = sharePointToken(ONEDRIVE, 'cached');
    const fs = cacheHolding({ sharepoint_tokens: { [ONEDRIVE]: { access_token: cached, expires_on: now() + 3600 } } });
    expect(await ladderOn(fs, unreachable).issueToken({ tier: 'sharepoint', host: ONEDRIVE })).toEqual(ok(cached));
  });

  it('with no token for the host, the refresh token is redeemed for that host as the Teams web client, and the new token is handed out', async () => {
    const minted = sharePointToken(ONEDRIVE, 'minted');
    const endpoint = tokenEndpoint([minted]);
    expect(await ladderOn(cacheHolding({}), endpoint).issueToken({ tier: 'sharepoint', host: ONEDRIVE })).toEqual(ok(minted));
    expect(endpoint.redemptions).toEqual([
      {
        url: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
        scope: 'https://contoso-my.sharepoint.com/.default offline_access',
        clientId: '5e3ce6c0-2b1f-4285-8d4b-75ee78787346',
        refreshToken: 'the-refresh-token',
        origin: 'https://teams.microsoft.com',
      },
    ]);
  });

  // The 2026-07-15 lesson: a write that starts from an old copy of the cache
  // drops the tokens of the other tiers.
  it('keeps the new token under its host, saves the rotated refresh token, and leaves every other token of the cache as it was', async () => {
    const minted = sharePointToken(ONEDRIVE, 'minted');
    const others = {
      access_token: tokenFor('https://graph.microsoft.com', 'basic'),
      expires_on: now() + 3600,
      elevated_access_token: tokenFor('https://graph.microsoft.com', 'elevated'),
      elevated_expires_on: now() + 3600,
      chatsvcagg_access_token: tokenFor('https://chatsvcagg.teams.microsoft.com', 'chat'),
      chatsvcagg_expires_on: now() + 3600,
      chatsvcagg_region: 'emea',
      ic3_access_token: tokenFor('https://ic3.teams.office.com', 'ic3'),
      ic3_expires_on: now() + 3600,
      guest_tokens: { '8f2c1a4e-3b6d-4c9a-9e1f-2a7b5c8d0e3f': { access_token: tokenFor('https://graph.microsoft.com', 'guest'), expires_on: now() + 3600 } },
      signed_in_at: now() - 600,
    };
    const fs = cacheHolding(others);
    await ladderOn(fs, tokenEndpoint([minted])).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    const { sharepoint_tokens: saved, refresh_token: refreshToken, ...rest } = cacheOf(fs);
    expect(saved).toEqual({ [ONEDRIVE]: { access_token: minted, expires_on: expect.any(Number) } });
    expect(refreshToken).toBe('rotated-1');
    expect(JSON.stringify(rest)).toBe(JSON.stringify(others));
  });

  it('does not hand the token of one host to a request for another host: each host gets its own redemption, and both stay cached', async () => {
    const forOneDrive = sharePointToken(ONEDRIVE, 'onedrive');
    const forSite = sharePointToken(SITE, 'site');
    const endpoint = tokenEndpoint([forSite]);
    const fs = cacheHolding({ sharepoint_tokens: { [ONEDRIVE]: { access_token: forOneDrive, expires_on: now() + 3600 } } });
    expect(await ladderOn(fs, endpoint).issueToken({ tier: 'sharepoint', host: SITE })).toEqual(ok(forSite));
    expect(endpoint.redemptions.map((sent) => sent.scope)).toEqual(['https://contoso.sharepoint.com/.default offline_access']);
    expect(cacheOf(fs)['sharepoint_tokens']).toEqual({
      [ONEDRIVE]: { access_token: forOneDrive, expires_on: expect.any(Number) },
      [SITE]: { access_token: forSite, expires_on: expect.any(Number) },
    });
  });

  it('does not hand out a cached token that expires within five minutes, and redeems a new one', async () => {
    const minted = sharePointToken(ONEDRIVE, 'minted');
    const endpoint = tokenEndpoint([minted]);
    const fs = cacheHolding({ sharepoint_tokens: { [ONEDRIVE]: { access_token: sharePointToken(ONEDRIVE, 'old'), expires_on: now() + 200 } } });
    expect(await ladderOn(fs, endpoint).issueToken({ tier: 'sharepoint', host: ONEDRIVE })).toEqual(ok(minted));
    expect(endpoint.redemptions).toHaveLength(1);
  });

  it('with no refresh token in the cache, sends nothing, tells the caller to run login, and logs the skip for the tier', async () => {
    const endpoint = tokenEndpoint([sharePointToken(ONEDRIVE, 'never')]);
    const logger = createLoggerFake();
    const result = await ladderOn(cacheHolding({ refresh_token: '' }), endpoint, logger).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    expect(result).toMatchObject({ ok: false, error: { type: 'auth_failed', code: 'secondary_token_unavailable', message: expect.stringContaining('`{auth-bin} login`') } });
    expect(endpoint.redemptions).toEqual([]);
    expect(logger.calls).toContainEqual({ level: 'warn', event: 'auth.refresh.redeem_skipped', meta: { tier: 'sharepoint', reason: 'no_refresh_token' } });
  });

  it('sends one redemption when two requests for the same host arrive at once, and both get the same token', async () => {
    const minted = sharePointToken(ONEDRIVE, 'minted');
    const endpoint = tokenEndpoint([minted, sharePointToken(ONEDRIVE, 'second')]);
    const ladder = ladderOn(cacheHolding({}), endpoint);
    const both = await Promise.all([ladder.issueToken({ tier: 'sharepoint', host: ONEDRIVE }), ladder.issueToken({ tier: 'sharepoint', host: ONEDRIVE })]);
    expect(both).toEqual([ok(minted), ok(minted)]);
    expect(endpoint.redemptions).toHaveLength(1);
  });

  // Entra names the SharePoint resource by the URL of the host, or by the app id
  // of SharePoint Online at the tenant. A token for anything else (Graph, by a
  // wrong scope) is not a SharePoint token, and is not kept.
  it('refuses an answer token whose audience is not SharePoint, keeps nothing of it, and accepts the SharePoint audience forms', async () => {
    const fs = cacheHolding({});
    const graph = await ladderOn(fs, tokenEndpoint([tokenFor('https://graph.microsoft.com', 'graph')])).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    const message = graph.ok ? '' : JSON.stringify(graph.error);
    expect(message).toContain('audience class another_audience');
    for (const part of ['graph', 'microsoft.com', 'https', TENANT]) expect(message).not.toContain(part);
    expect(graph).toMatchObject({ ok: false, error: { type: 'auth_failed', code: 'secondary_token_unavailable', message: expect.stringContaining('unusable') } });
    expect(cacheOf(fs)['sharepoint_tokens']).toBeUndefined();
    expect(cacheOf(fs)['refresh_token']).toBe('rotated-1');
    const refused: ReadonlyArray<[AccessToken, string, ReadonlyArray<string>]> = [
      [tokenFor('https://contoso.sharepoint.com', 'site'), 'url_of_another_host', ['contoso', 'sharepoint.com', 'https']],
      [tokenFor(`00000003-0000-0ff1-ce00-000000000000/contoso.sharepoint.com@${TENANT}`, 'site'), 'app_id_with_another_host', ['00000003', 'contoso', TENANT]],
      [jwt({ exp: now() + 3600, tid: TENANT, name: 'no-audience' }), 'no_audience', [TENANT]],
    ];
    for (const [answer, audienceClass, parts] of refused) {
      const result = await ladderOn(cacheHolding({}), tokenEndpoint([answer])).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
      const said = result.ok ? '' : JSON.stringify(result.error);
      expect(said).toContain(`unusable token (audience class ${audienceClass})`);
      for (const part of parts) expect(said).not.toContain(part);
    }
    const forms = [
      '00000003-0000-0ff1-ce00-000000000000',
      `00000003-0000-0ff1-ce00-000000000000@${TENANT}`,
      `00000003-0000-0ff1-ce00-000000000000/contoso-my.sharepoint.com@${TENANT}`,
    ];
    for (const aud of forms) {
      const minted = tokenFor(aud, 'minted');
      expect(await ladderOn(cacheHolding({}), tokenEndpoint([minted])).issueToken({ tier: 'sharepoint', host: ONEDRIVE })).toEqual(ok(minted));
    }
  });
});

// A token endpoint that answers each redemption as `answer` says for its scope,
// and records what it was sent.
const endpointAnswering = (answer: (scope: string | null) => Response): FetchFn & { readonly redemptions: Redemption[] } => {
  const recorder = tokenEndpoint([]);
  const endpoint = async (url: string, init?: RequestInit): Promise<Response> => {
    await recorder(url, init);
    return answer(recorder.redemptions.at(-1)?.scope ?? null);
  };
  return Object.assign(endpoint, { redemptions: recorder.redemptions });
};

const refusal = (aadsts: string): Response =>
  new Response(JSON.stringify({ error: 'invalid_grant', error_description: `${aadsts}: refused. Trace ID: 0f3c2a1b` }), { status: 400 });
const LEAKED = 'eyJleaked-secret';
const SESSION = JSON.stringify({ access_token: '', expires_on: 0, refresh_token: 'the-refresh-token' });
const sessionOnDisk = (): FileSystemFake => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, SESSION);
  return fs;
};

describe('the sharepoint tier when no token can be had', () => {
  it('reports a refused redemption as secondary_token_unavailable, names the status and the AADSTS code, and writes nothing', async () => {
    const fs = sessionOnDisk();
    const result = await ladderOn(
      fs,
      endpointAnswering(() => refusal('AADSTS65001'))
    ).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    expect(result.ok ? '' : JSON.stringify(result.error)).toContain('AADSTS65001');
    expect(result).toMatchObject({ ok: false, error: { type: 'auth_failed', code: 'secondary_token_unavailable', message: expect.stringContaining('400') } });
    expect(fs.snapshot(CACHE_PATH)).toBe(SESSION);
  });

  it('a refused sharepoint redemption does not end the other tiers: the basic token still renews from the same refresh token', async () => {
    const graph = tokenFor('https://graph.microsoft.com', 'basic');
    const endpoint = endpointAnswering((scope) =>
      scope?.includes('sharepoint') === true ? refusal('AADSTS65001') : new Response(JSON.stringify({ access_token: graph, expires_in: 3600 }), { status: 200 })
    );
    const ladder = ladderOn(sessionOnDisk(), endpoint);
    await ladder.issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    expect(await ladder.issueToken({ tier: 'basic' })).toEqual(ok(graph));
    expect(endpoint.redemptions.map((sent) => sent.refreshToken)).toEqual(['the-refresh-token', 'the-refresh-token']);
  });

  it('reports a refresh token past the end of the sign-in session as the end of the session', async () => {
    const result = await ladderOn(
      sessionOnDisk(),
      endpointAnswering(() => refusal('AADSTS700084'))
    ).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    expect(result).toMatchObject({
      ok: false,
      error: { type: 'auth_failed', code: 'secondary_token_unavailable', cause: 'session_ended', message: expect.stringContaining('The sign-in session ended') },
    });
  });

  it('a 200 answer that is not a token names the status only, keeps the cache, and quotes nothing of the body in the result or the log', async () => {
    const fs = sessionOnDisk();
    const logger = createLoggerFake();
    const page = `<html><body>Sign in again. access_token=${LEAKED}</body></html>`;
    const result = await ladderOn(
      fs,
      endpointAnswering(() => new Response(page, { status: 200 })),
      logger
    ).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    expect(JSON.stringify([result, logger.calls])).not.toContain('leaked');
    expect(result).toMatchObject({ ok: false, error: { code: 'secondary_token_unavailable', message: expect.stringContaining('refresh failed (200)') } });
    expect(fs.snapshot(CACHE_PATH)).toBe(SESSION);
  });
});

describe('the sharepoint tier replays a token a service refused', () => {
  it('redeems past the refused token when the cache still holds it, and hands back a newer cached token with no request', async () => {
    const refused = sharePointToken(ONEDRIVE, 'refused');
    const minted = sharePointToken(ONEDRIVE, 'minted');
    const fingerprint = await tokenFingerprint(refused);
    const endpoint = tokenEndpoint([minted]);
    const holdingRefused = cacheHolding({ sharepoint_tokens: { [ONEDRIVE]: { access_token: refused, expires_on: now() + 3600 } } });
    expect(await ladderOn(holdingRefused, endpoint).issueToken({ tier: 'sharepoint', host: ONEDRIVE }, fingerprint)).toEqual(ok(minted));
    expect(endpoint.redemptions).toHaveLength(1);

    const newer = sharePointToken(ONEDRIVE, 'newer');
    const holdingNewer = cacheHolding({ sharepoint_tokens: { [ONEDRIVE]: { access_token: newer, expires_on: now() + 3600 } } });
    expect(await ladderOn(holdingNewer, unreachable).issueToken({ tier: 'sharepoint', host: ONEDRIVE }, fingerprint)).toEqual(ok(newer));
  });

  // Rule 27: the events name the tier, never the host, a token or the refresh token.
  it('logs no token, no refresh token and no host in any of its events', async () => {
    const logger = createLoggerFake();
    const cached = sharePointToken(ONEDRIVE, 'cached');
    const minted = sharePointToken(SITE, 'minted');
    await ladderOn(cacheHolding({ sharepoint_tokens: { [ONEDRIVE]: { access_token: cached, expires_on: now() + 3600 } } }), unreachable, logger).issueToken({
      tier: 'sharepoint',
      host: ONEDRIVE,
    });
    await ladderOn(cacheHolding({}), tokenEndpoint([minted]), logger).issueToken({ tier: 'sharepoint', host: SITE });
    await ladderOn(cacheHolding({}), tokenEndpoint([minted]), logger).issueToken({ tier: 'sharepoint', host: SITE }, await tokenFingerprint(cached));
    await ladderOn(
      sessionOnDisk(),
      endpointAnswering(() => refusal('AADSTS65001')),
      logger
    ).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    await ladderOn(cacheHolding({ refresh_token: '' }), unreachable, logger).issueToken({ tier: 'sharepoint', host: ONEDRIVE });
    const events = JSON.stringify(logger.calls);
    expect(logger.calls.length).toBeGreaterThan(4);
    for (const secret of ['eyJ', 'the-refresh-token', 'rotated-', 'contoso', 'sharepoint.com']) expect(events).not.toContain(secret);
  });
});

describe('the token report lists the cached SharePoint tokens, one per host', () => {
  const FABRIKAM = 'fabrikam-my.sharepoint.com';
  const basic = (): AccessToken => tokenFor('https://graph.microsoft.com', 'basic');
  const hostToken = (host: string, expiresOn: number): { access_token: string; expires_on: number } => ({
    access_token: jwt({ exp: expiresOn, aud: `https://${host}`, scp: 'AllSites.Read', tid: TENANT }),
    expires_on: expiresOn,
  });

  it('reports each cached host from the cache alone, sorted by host, fresh or expired, and logs no host', async () => {
    const fs = cacheHolding({ access_token: basic(), sharepoint_tokens: { [FABRIKAM]: hostToken(FABRIKAM, now() - 600), [ONEDRIVE]: hostToken(ONEDRIVE, now() + 3600) } });
    const endpoint = tokenEndpoint([]);
    const logger = createLoggerFake();
    const report = await ladderOn(fs, endpoint, logger).getTokenInfo();
    expect(JSON.stringify(logger.calls)).not.toContain('contoso');
    expect(JSON.stringify(logger.calls)).not.toContain('fabrikam');
    expect(endpoint.redemptions).toEqual([]);
    const hosts = report.ok ? report.value.sharepoint : undefined;
    expect(Object.keys(hosts ?? {})).toEqual([ONEDRIVE, FABRIKAM]);
    expect(hosts?.[ONEDRIVE]).toEqual({ available: true, expiresInSeconds: expect.any(Number), scopes: ['AllSites.Read'], refresh: 'automatic' });
    expect(hosts?.[FABRIKAM]).toMatchObject({ available: false, scopes: ['AllSites.Read'], refresh: 'automatic' });
    expect(hosts?.[FABRIKAM]?.expiresInSeconds).toBeLessThan(0);
  });

  it('reports no cache key that is not a SharePoint host, and has no sharepoint member when no host is cached', async () => {
    const odd = {
      'evil.example': hostToken('evil.example', now() + 3600),
      'contoso.sharepoint.com:443': hostToken(SITE, now() + 3600),
      'Contoso.sharepoint.com': hostToken(SITE, now() + 3600),
      [SITE]: hostToken(SITE, now() + 3600),
    };
    const listed = await ladderOn(cacheHolding({ access_token: basic(), sharepoint_tokens: odd }), unreachable).getTokenInfo();
    expect(Object.keys((listed.ok ? listed.value.sharepoint : undefined) ?? {})).toEqual([SITE]);
    const cold = await ladderOn(cacheHolding({ access_token: basic() }), unreachable).getTokenInfo();
    expect(cold.ok && Object.hasOwn(cold.value, 'sharepoint')).toBe(false);
    expect(cold.ok).toBe(true);
  });
});

import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { TokenInfo, TokenReport } from '../ports/token-report.ts';
import { execute } from './status.ts';

const BASIC_READS = 'mail, files, calendar, people, tasks, notes (most commands)';

const tokenInfo = (over: Partial<TokenInfo> = {}): TokenInfo => ({
  scopes: ['Mail.Read', 'Files.Read.All'],
  audience: 'https://graph.microsoft.com',
  expiresAt: '2026-12-31T00:00:00.000Z',
  expiresInSeconds: 3600,
  refreshTokenCached: true,
  elevated: { available: true, expiresInSeconds: 1800, scopes: ['Chat.ReadBasic'], refresh: 'interactive' },
  chatsvcagg: { available: true, expiresInSeconds: 5400, scopes: ['user_impersonation'], refresh: 'automatic' },
  ic3: { available: false, expiresInSeconds: undefined, scopes: [], refresh: 'automatic', reason: 'not cached' },
  ...over,
});

const statusOf = async (info: TokenInfo): ReturnType<typeof execute> => execute({ getTokenInfo: async () => ok(info) });

describe('status', () => {
  it('reports the tokens, each with its scopes, its refresh method and the data that it lets you read, and the refresh hint', async () => {
    const result = await statusOf(tokenInfo());
    expect(result).toEqual(
      ok({
        basic: { available: true, expiresInSeconds: 3600, scopes: ['Mail.Read', 'Files.Read.All'], refresh: 'automatic', reads: BASIC_READS },
        elevated: { available: true, expiresInSeconds: 1800, scopes: ['Chat.ReadBasic'], refresh: 'interactive', reads: 'file version history, Teams chat list' },
        chatsvcagg: { available: true, expiresInSeconds: 5400, scopes: ['user_impersonation'], refresh: 'automatic', reads: 'Teams chat message content' },
        ic3: { available: false, expiresInSeconds: undefined, scopes: [], refresh: 'automatic', reason: 'not cached', reads: 'Teams chat history' },
        sharepoint: { reads: 'Teams meeting transcripts, from the recording file', refresh: 'automatic', reason: expect.stringContaining('no SharePoint token yet') },
        refreshToken: 'cached',
        session: { reason: expect.stringContaining('not known') },
        hint: expect.stringContaining('{auth-bin} login'),
      })
    );
  });

  it('has only the keys basic, elevated, chatsvcagg, ic3, sharepoint, refreshToken, session and hint, with no loose fields of the basic token', async () => {
    const result = await statusOf(tokenInfo());
    expect(result.ok).toBe(true);
    if (result.ok) expect(Object.keys(result.value)).toEqual(['basic', 'elevated', 'chatsvcagg', 'ic3', 'sharepoint', 'refreshToken', 'session', 'hint']);
  });

  it('reports the basic token as available, with no reason, when more than 5 minutes remain before its expiry', async () => {
    const result = await statusOf(tokenInfo({ expiresInSeconds: 301 }));
    expect(result.ok).toBe(true);
    if (result.ok)
      expect(result.value.basic).toEqual({ available: true, expiresInSeconds: 301, scopes: ['Mail.Read', 'Files.Read.All'], refresh: 'automatic', reads: BASIC_READS });
  });

  it.each([300, 120])('reports the basic token as unavailable, with a reason, when %i seconds remain before its expiry', async (seconds) => {
    const result = await statusOf(tokenInfo({ expiresInSeconds: seconds }));
    expect(result.ok).toBe(true);
    if (result.ok)
      expect(result.value.basic).toEqual({
        available: false,
        expiresInSeconds: seconds,
        scopes: ['Mail.Read', 'Files.Read.All'],
        refresh: 'automatic',
        reason: expect.stringContaining('{auth-bin} login'),
        reads: BASIC_READS,
      });
  });

  it('gives the error of the token cache with no change, for example not_authenticated', async () => {
    const error = { type: 'auth_failed' as const, message: 'Not signed in: there is no cached token to inspect. Run `ask-marcel-office login`.', code: 'not_authenticated' };
    const failingReport: TokenReport = { getTokenInfo: async () => err(error) };
    const result = await execute(failingReport);
    expect(result).toEqual(err(error));
  });
});

describe('status of the sharepoint tokens, one block per host', () => {
  const SHAREPOINT_READS = 'Teams meeting transcripts, from the recording file';
  const ENDED = { endsAt: '2026-12-20T09:00:00.000Z', endsInSeconds: -600 };
  const sharePointOf = async (info: TokenInfo): Promise<unknown> => {
    const result = await statusOf(info);
    return result.ok ? result.value.sharepoint : undefined;
  };
  const host = (expiresInSeconds: number): TokenInfo['ic3'] => ({ available: expiresInSeconds > 300, expiresInSeconds, scopes: ['AllSites.Read'], refresh: 'automatic' });

  it('with no host cached, says that the first read of a recording fetches a token, and lists no hosts', async () => {
    expect(await sharePointOf(tokenInfo())).toEqual({
      reads: SHAREPOINT_READS,
      refresh: 'automatic',
      reason: 'no SharePoint token yet. The first read of a recording fetches one for the host of that recording, from the shared refresh token.',
    });
  });

  it.each([
    ['the token cache holds no refresh token', { refreshTokenCached: false }, 'holds no refresh token'],
    ['the sign-in session ended', { session: ENDED }, 'session ended'],
  ] as const)('with no host cached and %s, the refresh is interactive and the reason names login', async (_case, over, cause) => {
    const block = (await sharePointOf(tokenInfo(over))) as { refresh: string; reason: string };
    expect(block.refresh).toBe('interactive');
    expect(block.reason).toContain(cause);
    expect(block.reason).toContain('{auth-bin} login');
  });

  it.each([
    ['the token cache holds no refresh token', { refreshTokenCached: false }],
    ['the sign-in session ended', { session: ENDED }],
  ] as const)('shows a host whose token ended, when %s, as unavailable with a reason that names login and promises no new token', async (_case, over) => {
    const block = (await sharePointOf(tokenInfo({ ...over, sharepoint: { 'contoso-my.sharepoint.com': host(-600) } }))) as {
      refresh: string;
      hosts: Record<string, { available: boolean; reason: string }>;
    };
    const ended = block.hosts['contoso-my.sharepoint.com'];
    expect(block.refresh).toBe('interactive');
    expect(ended?.available).toBe(false);
    expect(ended?.reason).toContain('cannot renew itself');
    expect(ended?.reason).toContain('{auth-bin} login');
    expect(ended?.reason).not.toContain('next read');
  });

  it('gives one block per cached host, keyed by host and sorted by host whatever the order of the report', async () => {
    const report = tokenInfo({ sharepoint: { 'fabrikam-my.sharepoint.com': host(2400), 'contoso.sharepoint.com': host(3000) } });
    expect(await sharePointOf(report)).toEqual({
      reads: SHAREPOINT_READS,
      refresh: 'automatic',
      hosts: {
        'contoso.sharepoint.com': { available: true, expiresInSeconds: 3000, scopes: ['AllSites.Read'] },
        'fabrikam-my.sharepoint.com': { available: true, expiresInSeconds: 2400, scopes: ['AllSites.Read'] },
      },
    });
    const block = (await sharePointOf(report)) as { hosts: Record<string, unknown> };
    expect(Object.keys(block.hosts)).toEqual(['contoso.sharepoint.com', 'fabrikam-my.sharepoint.com']);
  });

  it('shows a host whose token expires in 5 minutes or less as unavailable, with the reason, and keeps the other host available', async () => {
    const block = (await sharePointOf(tokenInfo({ sharepoint: { 'contoso-my.sharepoint.com': host(300), 'contoso.sharepoint.com': host(3000) } }))) as {
      hosts: Record<string, unknown>;
    };
    expect(block.hosts['contoso-my.sharepoint.com']).toEqual({
      available: false,
      expiresInSeconds: 300,
      scopes: ['AllSites.Read'],
      reason: 'expired, or expires in 5 minutes or less. The next read of a recording on this host fetches a new one from the shared refresh token.',
    });
    expect(block.hosts['contoso.sharepoint.com']).toEqual({ available: true, expiresInSeconds: 3000, scopes: ['AllSites.Read'] });
  });
});

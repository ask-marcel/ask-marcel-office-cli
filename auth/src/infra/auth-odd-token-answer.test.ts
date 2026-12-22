import { describe, expect, it } from 'bun:test';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createAuthLadder } from './auth.ts';

// Entra takes a refresh token one time. So an answer that is odd in another
// field still gives its new refresh token to the cache, and an answer with an
// empty one never takes the place of the good one.

const CACHE_PATH = '/virtual/token-cache.json';
const PARTNER = tenantIdUnsafe('aaaaaaaa-1111-2222-3333-444444444444');
const HOST = sharePointHostUnsafe('contoso.sharepoint.com');

type Ladder = ReturnType<typeof createAuthLadder>;
type Session = { readonly ladder: Ladder; readonly cache: () => Record<string, unknown> };

const answering = (answer: Record<string, unknown>): Session => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: 'expired', expires_on: 0, refresh_token: 'the-refresh-token', chatsvcagg_region: 'emea' }));
  const ladder = createAuthLadder({
    cachePath: CACHE_PATH,
    browserProfileDir: '/virtual/profile',
    logger: createLoggerFake(),
    fs,
    interactive: false,
    fetchFn: async () => new Response(JSON.stringify(answer)),
  });
  return { ladder, cache: () => JSON.parse(fs.snapshot(CACHE_PATH) ?? '{}') as Record<string, unknown> };
};

const now = (): number => Math.floor(Date.now() / 1000);
const graphToken = (): string => unsignedJwt({ exp: now() + 3600, aud: 'https://graph.microsoft.com' });

const TIERS: ReadonlyArray<{ readonly name: string; readonly ask: (ladder: Ladder) => Promise<{ readonly ok: boolean }> }> = [
  { name: 'basic', ask: async (ladder) => ladder.getAccessToken() },
  { name: 'Teams chat', ask: async (ladder) => ladder.getChatsvcaggAccessToken() },
  { name: 'Teams chat history', ask: async (ladder) => ladder.getIc3AccessToken() },
  { name: 'guest', ask: async (ladder) => ladder.getGuestAccessToken(PARTNER) },
  { name: 'SharePoint', ask: async (ladder) => ladder.issueToken({ tier: 'sharepoint', host: HOST }) },
];

describe('an odd answer of the token endpoint', () => {
  for (const { name, ask } of TIERS) {
    it(`keeps the new refresh token of a ${name} redemption whose access token is null or no text`, async () => {
      for (const access of [null, 42]) {
        const { ladder, cache } = answering({ access_token: access, expires_in: 3600, refresh_token: 'rotated' });
        expect((await ask(ladder)).ok).toBe(false);
        expect(cache()['refresh_token']).toBe('rotated');
      }
    });

    it(`keeps the refresh token in the cache when a ${name} redemption gives an empty one`, async () => {
      const { ladder, cache } = answering({ access_token: 'not a token', expires_in: 3600, refresh_token: '' });
      expect((await ask(ladder)).ok).toBe(false);
      expect(cache()['refresh_token']).toBe('the-refresh-token');
    });
  }

  it('keeps the refresh token in the cache when a good basic answer gives an empty one', async () => {
    const { ladder, cache } = answering({ access_token: graphToken(), expires_in: 3600, refresh_token: '' });
    expect((await ladder.getAccessToken()).ok).toBe(true);
    expect(cache()['refresh_token']).toBe('the-refresh-token');
  });

  it('takes a lifetime that is written as text', async () => {
    const { ladder, cache } = answering({ access_token: graphToken(), expires_in: '3600', refresh_token: 'rotated' });
    expect((await ladder.getAccessToken()).ok).toBe(true);
    expect(cache()['refresh_token']).toBe('rotated');
    expect(Math.abs(Number(cache()['expires_on']) - now() - 3600)).toBeLessThan(5);
  });

  it('refuses a null access token next to an empty refresh token, and keeps the one in the cache', async () => {
    const { ladder, cache } = answering({ access_token: null, expires_in: 3600, refresh_token: '' });
    expect(await ladder.getGuestAccessToken(PARTNER)).toMatchObject({ ok: false, error: { message: expect.stringContaining('its answer is not a token response') } });
    expect(cache()['refresh_token']).toBe('the-refresh-token');
  });

  it('keeps the new refresh token, and gives the access token no lifetime, when the lifetime is no number', async () => {
    for (const lifetime of ['soon', '3600.5', null]) {
      const minted = graphToken();
      const { ladder, cache } = answering({ access_token: minted, expires_in: lifetime, refresh_token: 'rotated' });
      expect(await ladder.getAccessToken()).toMatchObject({ ok: true, value: minted });
      expect(cache()['refresh_token']).toBe('rotated');
      expect(Number(cache()['expires_on'])).toBeLessThanOrEqual(now());
    }
  });

  it('refuses a lifetime that is no number when there is no new refresh token to keep', async () => {
    const { ladder } = answering({ access_token: graphToken(), expires_in: 'soon' });
    expect(await ladder.getGuestAccessToken(PARTNER)).toMatchObject({ ok: false, error: { message: expect.stringContaining('its answer is not a token response') } });
  });

  it('still refuses an answer with no new refresh token and an access token that is no text', async () => {
    const { ladder } = answering({ access_token: null, expires_in: 3600 });
    expect(await ladder.getGuestAccessToken(PARTNER)).toMatchObject({ ok: false, error: { message: expect.stringContaining('its answer is not a token response') } });
  });
});

import { describe, expect, it } from 'bun:test';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import { createAuthLadder } from './auth.ts';

// A tenant can ask for a new sign-in after a few hours (a sign-in frequency
// policy). Entra then refuses the refresh token with AADSTS70043, not with the
// AADSTS700084 of the limit of about 24 hours. For the caller it is the same
// event, with the same remedy: the sign-in session ended, run a plain `login`.

const CACHE_PATH = '/virtual/token-cache.json';
const PARTNER = tenantIdUnsafe('aaaaaaaa-1111-2222-3333-444444444444');

const refusedWith = (code: string): ReturnType<typeof createAuthLadder> => {
  const fs = createFileSystemFake();
  fs.seed(CACHE_PATH, JSON.stringify({ access_token: 'expired', expires_on: 0, refresh_token: 'the-refresh-token', chatsvcagg_region: 'emea' }));
  const body = JSON.stringify({ error: 'invalid_grant', error_description: `${code}: The refresh token has expired or is invalid. eyJleaked-secret` });
  return createAuthLadder({
    cachePath: CACHE_PATH,
    browserProfileDir: '/virtual/profile',
    logger: createLoggerFake(),
    fs,
    interactive: false,
    fetchFn: async () => new Response(body, { status: 400, headers: { 'content-type': 'application/json' } }),
  });
};

const failureOf = (result: unknown): { readonly message: string; readonly code?: string; readonly cause?: string } => {
  expect(result).toMatchObject({ ok: false, error: { type: 'auth_failed' } });
  return (result as { error: { message: string; code?: string; cause?: string } }).error;
};

describe('a redemption that Entra refuses because of the sign-in frequency of the tenant', () => {
  it('tells the caller of a basic token that the session ended, names the code of Entra and gives a plain login', async () => {
    const failure = failureOf(await refusedWith('AADSTS70043').getAccessToken());
    expect(failure).toMatchObject({ code: 'not_authenticated', cause: 'session_ended' });
    expect(failure.message).toContain('The sign-in session ended');
    expect(failure.message).toContain('the basic (Microsoft Graph) token (AADSTS70043)');
    expect(failure.message).toContain('a sign-in policy of your organization can make it shorter');
    expect(failure.message).toContain('Run `{auth-bin} login`');
    expect(failure.message).not.toContain('AADSTS700084');
    expect(failure.message).not.toContain('leaked');
  });

  it('tells the caller of a Teams chat token the same', async () => {
    const failure = failureOf(await refusedWith('AADSTS70043').getChatsvcaggAccessToken());
    expect(failure).toMatchObject({ code: 'secondary_token_unavailable', cause: 'session_ended' });
    expect(failure.message).toContain('the chatsvcagg (Teams chat) token (AADSTS70043)');
  });

  it('tells the caller of a guest token the same, not a refusal of the partner tenant', async () => {
    const failure = failureOf(await refusedWith('AADSTS70043').getGuestAccessToken(PARTNER));
    expect(failure).toMatchObject({ code: 'secondary_token_unavailable', cause: 'session_ended' });
    expect(failure.message).toContain('AADSTS70043');
    expect(failure.message).not.toContain('you may not be a guest');
  });

  it('tells the caller of a SharePoint token the same', async () => {
    const failure = failureOf(await refusedWith('AADSTS70043').issueToken({ tier: 'sharepoint', host: sharePointHostUnsafe('contoso.sharepoint.com') }));
    expect(failure).toMatchObject({ code: 'secondary_token_unavailable', cause: 'session_ended' });
    expect(failure.message).toContain('AADSTS70043');
  });

  it('still names AADSTS700084 when the session reached the limit of about 24 hours', async () => {
    const failure = failureOf(await refusedWith('AADSTS700084').getAccessToken());
    expect(failure.cause).toBe('session_ended');
    expect(failure.message).toContain('the basic (Microsoft Graph) token (AADSTS700084)');
  });

  it('gives no such cause for a code that only starts with the same digits', async () => {
    const failure = failureOf(await refusedWith('AADSTS700430').getAccessToken());
    expect(failure.code).toBe('not_authenticated');
    expect(failure.cause).toBeUndefined();
  });
});

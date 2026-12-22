import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { tokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import { fakeAuthManager } from '../test-helpers/auth-manager-fake.ts';
import type { TokenIssuer } from '../use-cases/ports/token-issuer.ts';
import { createAuthManagerTokenSource } from './auth-token-source.ts';
import type { FetchFn } from '@ask-marcel/office-core/infra/graph-request.ts';
import { createReadGraph } from '@ask-marcel/office-core/infra/read-graph.ts';

const TENANT = tenantIdUnsafe('11111111-2222-3333-4444-555555555555');
const segment = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url');
const jwt = (name: string): AccessToken => accessTokenUnsafe(`${segment({ alg: 'RS256' })}.${segment({ name })}.sig`);
const REFUSED = jwt('refused');

// The in-process ladder: its plain getters hand out the refused token, and its
// issuer records each ask past a refused token and answers a fresh one.
const ladder = (issued: string[]): ReturnType<typeof fakeAuthManager> & Pick<TokenIssuer, 'issueToken'> => ({
  ...fakeAuthManager({
    getAccessToken: async () => ok(REFUSED),
    getElevatedAccessToken: async () => ok(REFUSED),
    getGuestAccessToken: async () => ok(REFUSED),
  }),
  issueToken: async (request, rejected) => {
    issued.push(`${request.tier} past ${rejected}`);
    return ok(jwt('fresh'));
  },
});

describe('a Graph token that Graph refused, replayed through the in-process ladder', () => {
  it('hands out a sharepoint token for its host through the ladder, and replays a refused one through issueToken past its fingerprint', async () => {
    const host = sharePointHostUnsafe('contoso-my.sharepoint.com');
    const issued: string[] = [];
    const source = createAuthManagerTokenSource({
      ...fakeAuthManager(),
      issueToken: async (request, rejected) => {
        issued.push(`${request.tier} ${'host' in request ? request.host : ''} past ${rejected}`);
        return ok(jwt('fresh'));
      },
    });
    expect(await source.sharePointToken(host)).toEqual(ok(jwt('fresh')));
    expect(await source.sharePointToken(host, { rejected: REFUSED })).toEqual(ok(jwt('fresh')));
    expect(issued).toEqual([`sharepoint ${host} past undefined`, `sharepoint ${host} past ${await tokenFingerprint(REFUSED)}`]);
  });

  it('gives secondary_token_unavailable for a SharePoint host when the manager has no token issuer, with a message that names no host and no token', async () => {
    const host = sharePointHostUnsafe('contoso-my.sharepoint.com');
    const result = await createAuthManagerTokenSource(fakeAuthManager()).sharePointToken(host, { rejected: REFUSED });
    if (result.ok || result.error.type !== 'auth_failed') throw new Error('expected an auth_failed error');
    expect(result.error.code).toBe('secondary_token_unavailable');
    expect(result.error.message).toContain('has no token issuer');
    for (const secret of [host, REFUSED]) expect(result.error.message).not.toContain(secret);
  });

  it('asks the ladder for a basic token past the refused one by its fingerprint, which never opens a browser', async () => {
    const issued: string[] = [];
    const source = createAuthManagerTokenSource(ladder(issued));
    expect(await source.graphToken('basic', { rejected: REFUSED })).toEqual(ok(jwt('fresh')));
    expect(issued).toEqual([`basic past ${await tokenFingerprint(REFUSED)}`]);
  });

  it('asks the ladder for a guest token of the same partner tenant past the refused one', async () => {
    const issued: string[] = [];
    const source = createAuthManagerTokenSource(ladder(issued));
    expect(await source.guestToken(TENANT, { rejected: REFUSED })).toEqual(ok(jwt('fresh')));
    expect(issued).toEqual([`guest past ${await tokenFingerprint(REFUSED)}`]);
  });

  it('takes a plain basic or guest token from the getters when nothing was refused', async () => {
    const issued: string[] = [];
    const source = createAuthManagerTokenSource(ladder(issued));
    expect(await source.graphToken('basic')).toEqual(ok(REFUSED));
    expect(await source.guestToken(TENANT)).toEqual(ok(REFUSED));
    expect(issued).toEqual([]);
  });

  it('asks a manager with no issuer (a library caller bringing its own) its own getter again, which may answer the same token', async () => {
    const source = createAuthManagerTokenSource(fakeAuthManager({ getAccessToken: async () => ok(REFUSED), getGuestAccessToken: async () => ok(REFUSED) }));
    expect(await source.graphToken('basic', { rejected: REFUSED })).toEqual(ok(REFUSED));
    expect(await source.guestToken(TENANT, { rejected: REFUSED })).toEqual(ok(REFUSED));
  });

  it('sends a refused request once more when a manager with no issuer answers a different token from its own getter, and never more', async () => {
    const handed = [jwt('first'), jwt('second')];
    const auth = fakeAuthManager({ getAccessToken: async () => ok(handed.shift() ?? jwt('third')) });
    const seen: string[] = [];
    const fetchFn: FetchFn = async (_url, init) => {
      const bearer = new Headers(init?.headers).get('authorization') ?? '';
      seen.push(bearer);
      return Response.json({ error: { code: 'InvalidAuthenticationToken', message: 'expired' } }, { status: 401 });
    };
    const result = await createReadGraph(createAuthManagerTokenSource(auth), fetchFn).get('/me');
    expect(result.ok).toBe(false);
    expect(seen).toEqual([`Bearer ${jwt('first')}`, `Bearer ${jwt('second')}`]);
  });

  it('never replays the elevated tier: it has no refresh token, so only a browser could renew it', async () => {
    const issued: string[] = [];
    const source = createAuthManagerTokenSource(ladder(issued));
    expect(await source.graphToken('elevated', { rejected: REFUSED })).toEqual(ok(REFUSED));
    expect(issued).toEqual([]);
  });
});

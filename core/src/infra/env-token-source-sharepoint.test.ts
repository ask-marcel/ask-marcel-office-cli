import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '../domain/access-token.ts';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import type { Result } from '../domain/result.ts';
import { ok } from '../domain/result.ts';
import { sharePointHostUnsafe } from '../domain/sharepoint-host.ts';
import type { SharePointTokenSource } from '../use-cases/ports/sharepoint-token-source.ts';
import type { TokenError } from '../use-cases/ports/token-source.ts';
import { createEnvSharePointTokenSource } from './env-token-source-sharepoint.ts';

// A SharePoint token that a caller puts in ASKMARCEL_TOKEN_SHAREPOINT, in front
// of the token helper.

const ONEDRIVE = sharePointHostUnsafe('contoso-my.sharepoint.com');
const SITE = sharePointHostUnsafe('contoso.sharepoint.com');
const inAnHour = (): number => Math.floor(Date.now() / 1000) + 3600;
const segment = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url');
const jwt = (claims: Record<string, unknown>): AccessToken => accessTokenUnsafe(`${segment({ alg: 'RS256' })}.${segment(claims)}.sig`);
const forHost = (host: string): AccessToken => jwt({ exp: inAnHour(), aud: `https://${host}` });

type HelperFake = SharePointTokenSource & { readonly asked: ReadonlyArray<string> };

// The token helper behind the environment: it records each host it is asked for.
const helperFake = (): HelperFake => {
  const asked: string[] = [];
  return {
    asked,
    sharePointToken: async (host) => {
      asked.push(host);
      return ok(forHost(host));
    },
  };
};

const invalid = (result: Result<unknown, TokenError>): string => {
  if (result.ok || result.error.type !== 'auth_failed' || result.error.code !== 'env_token_invalid') throw new Error('expected env_token_invalid');
  return result.error.message;
};

describe('a SharePoint token from the environment', () => {
  it('hands out the token in ASKMARCEL_TOKEN_SHAREPOINT for its own host and never asks the token helper', async () => {
    const token = forHost(ONEDRIVE);
    const helper = helperFake();
    expect(await createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: token }, helper).sharePointToken(ONEDRIVE)).toEqual(ok(token));
    expect(helper.asked).toEqual([]);
  });

  it('hands out the token in ASKMARCEL_TOKEN_SHAREPOINT whose audience is the SharePoint app id alone for any host, and never asks the token helper', async () => {
    const token = jwt({ exp: inAnHour(), aud: '00000003-0000-0ff1-ce00-000000000000' });
    const helper = helperFake();
    const source = createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: token }, helper);
    for (const host of [ONEDRIVE, SITE]) expect(await source.sharePointToken(host)).toEqual(ok(token));
    expect(helper.asked).toEqual([]);
  });

  it('asks the token helper for the host, past a refused token, and hands out its token when ASKMARCEL_TOKEN_SHAREPOINT is not set', async () => {
    const [refused, fresh] = [forHost(SITE), forHost(ONEDRIVE)];
    const asked: unknown[] = [];
    const helper: SharePointTokenSource = {
      sharePointToken: async (host, options) => {
        asked.push([host, options]);
        return ok(fresh);
      },
    };
    expect(await createEnvSharePointTokenSource({}, helper).sharePointToken(ONEDRIVE, { rejected: refused })).toEqual(ok(fresh));
    expect(asked).toEqual([[ONEDRIVE, { rejected: refused }]]);
  });

  it('refuses the token for a request that names another host, naming the variable and the mismatch, never the value, and asks no helper', async () => {
    const token = forHost(SITE);
    const helper = helperFake();
    const message = invalid(await createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: token }, helper).sharePointToken(ONEDRIVE));
    expect(message).toContain('ASKMARCEL_TOKEN_SHAREPOINT');
    expect(message).toContain('another SharePoint host');
    expect(message).not.toContain(token);
    expect(message).not.toContain('contoso');
    expect(helper.asked).toEqual([]);
  });

  it('reads the host of an app id audience at a tenant, in any case: the token serves that host and is refused for another one', async () => {
    const token = jwt({ exp: inAnHour(), aud: '00000003-0000-0ff1-ce00-000000000000/Contoso-My.SharePoint.com@8f2c1a4e-3b6d-4c9a-9e1f-2a7b5c8d0e3f' });
    const source = createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: token }, helperFake());
    expect(await source.sharePointToken(ONEDRIVE)).toEqual(ok(token));
    expect(invalid(await source.sharePointToken(SITE))).toContain('another SharePoint host');
  });

  it('refuses a token that expires within five minutes, as the token helper does', async () => {
    const token = jwt({ exp: Math.floor(Date.now() / 1000) + 240, aud: `https://${ONEDRIVE}` });
    expect(invalid(await createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: token }, helperFake()).sharePointToken(ONEDRIVE))).toContain('expires within five minutes');
  });

  it('refuses an expired or a malformed value, naming the variable and never the value', async () => {
    const expired = jwt({ exp: Math.floor(Date.now() / 1000) - 60, aud: `https://${ONEDRIVE}` });
    for (const [value, reason] of [
      [expired, 'it has expired'],
      ['not-a-token', 'it is not a JWT'],
    ] as const) {
      const message = invalid(await createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: value }, helperFake()).sharePointToken(ONEDRIVE));
      expect(message).toContain('ASKMARCEL_TOKEN_SHAREPOINT');
      expect(message).toContain(reason);
      expect(message).toContain('Put a fresh token in it, or unset it');
      expect(message).not.toContain(value);
    }
  });

  it('refuses a token from the environment that SharePoint answered with a 401, and never replays it through the helper', async () => {
    const token = forHost(ONEDRIVE);
    const helper = helperFake();
    const message = invalid(await createEnvSharePointTokenSource({ ASKMARCEL_TOKEN_SHAREPOINT: token }, helper).sharePointToken(ONEDRIVE, { rejected: token }));
    expect(message).toContain('refused the token in ASKMARCEL_TOKEN_SHAREPOINT');
    expect(helper.asked).toEqual([]);
  });
});

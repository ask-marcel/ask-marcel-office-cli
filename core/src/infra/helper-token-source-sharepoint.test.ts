import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '../domain/access-token.ts';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import type { Result } from '../domain/result.ts';
import { ok } from '../domain/result.ts';
import { sharePointHostUnsafe } from '../domain/sharepoint-host.ts';
import { tokenFingerprint } from '../domain/token-fingerprint.ts';
import type { TokenError } from '../use-cases/ports/token-source.ts';
import { createHelperTokenSource } from './helper-token-source.ts';
import type { HelperToken } from './token-helper-answer.ts';
import type { TokenHelperRequest } from './token-helper-run.ts';

// SharePoint tokens from the token helper: one token per host, so one run per host.

const ONEDRIVE = sharePointHostUnsafe('contoso-my.sharepoint.com');
const SITE = sharePointHostUnsafe('contoso.sharepoint.com');
const inAnHour = Math.floor(Date.now() / 1000) + 3600;
const segment = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url');
const jwt = (name: string): AccessToken => accessTokenUnsafe(`${segment({ alg: 'RS256' })}.${segment({ name })}.sig`);

type Answer = Result<HelperToken, TokenError>;

describe('SharePoint tokens from the token helper', () => {
  it('runs the helper once for nine concurrent calls for one host, and once more for a second host', async () => {
    const held = Promise.withResolvers<Answer>();
    const runs: TokenHelperRequest[] = [];
    const source = createHelperTokenSource({
      ask: async (request) => {
        runs.push(request);
        return request.host === ONEDRIVE ? held.promise : ok({ token: jwt('site'), expiresOn: inAnHour });
      },
    });
    const pending = Array.from({ length: 9 }, () => source.sharePointToken(ONEDRIVE));
    expect(await source.sharePointToken(SITE)).toEqual(ok(jwt('site')));
    held.resolve(ok({ token: jwt('onedrive'), expiresOn: inAnHour }));
    expect(await Promise.all(pending)).toEqual(Array.from({ length: 9 }, () => ok(jwt('onedrive'))));
    expect(runs).toEqual([
      { tier: 'sharepoint', host: ONEDRIVE },
      { tier: 'sharepoint', host: SITE },
    ]);
  });

  it('asks the helper past a refused token by its fingerprint and the host, and never hands it the token', async () => {
    const refused = jwt('refused');
    const runs: TokenHelperRequest[] = [];
    const source = createHelperTokenSource({
      ask: async (request) => {
        runs.push(request);
        return ok({ token: jwt('fresh'), expiresOn: inAnHour });
      },
    });
    expect(await source.sharePointToken(ONEDRIVE, { rejected: refused })).toEqual(ok(jwt('fresh')));
    expect(runs).toEqual([{ tier: 'sharepoint', host: ONEDRIVE, rejected: await tokenFingerprint(refused) }]);
    expect(JSON.stringify(runs)).not.toContain(refused);
  });
});

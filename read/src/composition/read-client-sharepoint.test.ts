import { afterEach, beforeEach, describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import type { FetchMock } from '@ask-marcel/office-core/test-helpers/fetch-mock.ts';
import { installFetchMock } from '@ask-marcel/office-core/test-helpers/fetch-mock.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createReadClient } from './read-client.ts';

// The library client reads SharePoint as the bin does. The variable is set for
// the case and given back after it.

const HOST = sharePointHostUnsafe('contoso-my.sharepoint.com');
const VARIABLE = 'ASKMARCEL_TOKEN_SHAREPOINT';
let saved: string | undefined;
let fetches: FetchMock | undefined;

beforeEach(() => {
  saved = process.env[VARIABLE];
});

afterEach(() => {
  fetches?.restore();
  if (saved === undefined) delete process.env[VARIABLE];
  else process.env[VARIABLE] = saved;
});

describe('the SharePoint reader of the library client', () => {
  it('signs with the token of the SharePoint variable', async () => {
    fetches = installFetchMock([{ match: () => true, respond: () => Response.json({ value: [] }) }]);
    const token = unsignedJwt({ aud: `https://${HOST}`, exp: Math.floor(Date.now() / 1000) + 3600 });
    process.env[VARIABLE] = token;
    expect(await createReadClient().getSharePoint?.(HOST, '/_api/v2.1/drives', 'json')).toEqual(ok({ value: [] }));
    expect(new Headers(fetches.calls[0]?.init?.headers).get('authorization')).toBe(`Bearer ${token}`);
  });
});

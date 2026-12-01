import { describe, expect, it } from 'bun:test';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { tenantIdUnsafe } from '@ask-marcel/office-core/domain/tenant-id.ts';
import { fakeReadGraph } from '@ask-marcel/office-core/test-helpers/read-graph-fake.ts';
import { execute, meta } from './resolve-drive-share-link.ts';

/*
 * A sharing link to a file in the OneDrive of a colleague gives no access
 * through `/shares/{token}/driveItem` until the user redeems the link. The
 * command asks Graph to redeem the link for the request, with the header
 * `Prefer: redeemSharingLinkIfNecessary`. When Graph still refuses, the error
 * says that the link is not open to the signed-in user, and what the user can do.
 */

const PARTNER = tenantIdUnsafe('6f1e3a92-4b7c-4d51-9e2f-8a3b5c7d1e04');
const LINK = 'https://contoso-my.sharepoint.com/:x:/g/personal/robin_contoso_com/EaB1cD2eF';
const driveItem = { id: '01ABCDEF', name: 'Budget.xlsx', parentReference: { driveId: 'b!driveId' } };

const refusal = (status: number, code: string, message: string): Result<never, GraphError> => err({ type: 'api_error', status, message, code });

const NOT_OPEN = (graphWords: string): string =>
  `The sharing link is not open to the signed-in user (Graph answered: ${graphWords}). The link is for other people, or it is expired, or its owner removed it. Open the link in a browser with the same account: the browser accepts the link, or it lets you ask the owner for access. Then run the command again. You can also ask the owner to share the file with you.`;

describe('resolve-drive-share-link: the redeem of a sharing link', () => {
  it('asks Graph to redeem the link for this request when it reads the file of the link', async () => {
    const seen: Array<Record<string, string> | undefined> = [];
    const graph = fakeReadGraph({
      get: async (_path, extraHeaders) => {
        seen.push(extraHeaders);
        return ok(driveItem);
      },
    });
    expect(await execute(graph, { url: LINK })).toMatchObject({ ok: true, value: { driveId: 'b!driveId', itemId: '01ABCDEF' } });
    expect(seen).toEqual([{ Prefer: 'redeemSharingLinkIfNecessary' }]);
  });

  it('reads a link of a partner tenant on the guest token with the path of the link and the tenant, and with no redeem header', async () => {
    const guestCalls: unknown[][] = [];
    const graph = fakeReadGraph({
      get: async () => refusal(401, 'invalidAudienceUri', "Invalid audience Uri '00000003-0000-0ff1-ce00-000000000000'."),
      discoverTenantId: async () => ok(PARTNER),
      getGuest: async (...args) => {
        guestCalls.push(args);
        return ok(driveItem);
      },
    });
    expect(await execute(graph, { url: LINK })).toMatchObject({ ok: true, value: { tenantId: PARTNER } });
    expect(guestCalls).toEqual([[expect.stringMatching(/^\/shares\/u![A-Za-z0-9_-]+\/driveItem$/), PARTNER]]);
  });
});

describe('resolve-drive-share-link: a link that Graph refuses with accessDenied', () => {
  it('says that the link is not open to the signed-in user and what the user can do, and keeps the code and the words of Graph', async () => {
    const graph = fakeReadGraph({ get: async () => refusal(403, 'accessDenied', 'Access denied') });
    expect(await execute(graph, { url: LINK })).toEqual(err({ type: 'api_error', status: 403, code: 'accessDenied', message: NOT_OPEN('Access denied') }));
  });

  it('keeps the other words of Graph for a link that is gone', async () => {
    const gone = 'The sharing link no longer exists, or you do not have permission to access it.';
    const graph = fakeReadGraph({ get: async () => refusal(403, 'accessDenied', gone) });
    expect(await execute(graph, { url: LINK })).toEqual(err({ type: 'api_error', status: 403, code: 'accessDenied', message: NOT_OPEN(gone) }));
  });

  it('keeps the time to wait that Graph gave with the refusal', async () => {
    const graph = fakeReadGraph({ get: async () => err({ type: 'api_error', status: 403, message: 'Access denied', code: 'accessDenied', retryAfterSeconds: 7 }) });
    expect(await execute(graph, { url: LINK })).toMatchObject({ error: { code: 'accessDenied', retryAfterSeconds: 7 } });
  });

  it('gives each other refusal as Graph gave it', async () => {
    const notFound = refusal(404, 'itemNotFound', 'The resource could not be found.');
    const forbidden = refusal(403, 'notAllowed', 'Access denied');
    const offline: Result<never, GraphError> = err({ type: 'network_error', message: 'fetch failed' });
    for (const answer of [notFound, forbidden, offline]) {
      expect(await execute(fakeReadGraph({ get: async () => answer }), { url: LINK })).toEqual(answer);
    }
  });
});

describe('resolve-drive-share-link: its docs', () => {
  it('say that the command redeems the link for the request, and what an accessDenied answer means', () => {
    expect(meta.summary).toContain('`Prefer: redeemSharingLinkIfNecessary`');
    expect(meta.summary).toContain('`accessDenied`');
  });
});

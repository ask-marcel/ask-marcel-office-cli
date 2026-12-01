import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { TeamsRegion } from '../domain/teams-region.ts';
import type { TokenSource } from '../use-cases/ports/token-source.ts';
import type { FetchFn, GraphError } from './graph-request.ts';
import { createReadGraph } from './read-graph.ts';
import { createWriteGraph } from './write-graph.ts';

/*
 * The text of a network error names the method, the host and the path of the
 * request, and never its query. A download URL holds a temporary access value
 * in its query (`tempauth`), and a next-page link holds a cursor and the search
 * words of the user: none of them goes into an error text or a log line.
 */

const tokens: TokenSource = {
  graphToken: async (tier) => ok(accessTokenUnsafe(`${tier}-token`)),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

const failing: FetchFn = async () => {
  throw new Error('fetch failed');
};

const transient = (label: string): string => `fetch failed (${label}) — transient; retry once before treating as permanent`;
const networkError = (label: string): Result<never, GraphError> => err({ type: 'network_error', message: transient(label) });

const ACCESS_VALUES = ['v1.eyJzaXRlaWQiOiJUZW1wQXV0aCJ9', 'eyJhbGciOiJBY2Nlc3NUb2tlbiJ9', 'c2lnbmF0dXJlLXZhbHVl'];
const DOWNLOAD = 'https://contoso-my.sharepoint.com/personal/robin_contoso_com/_layouts/15/download.aspx';
const DOWNLOAD_QUERY = `UniqueId=6f1e3a92&tempauth=${ACCESS_VALUES[0]}&access_token=${ACCESS_VALUES[1]}&sig=${ACCESS_VALUES[2]}`;

describe('the text of a network error', () => {
  it('names the host and the path of a failed download, and none of the access values of its query', async () => {
    const result = await createReadGraph(tokens, failing).fetchUrl(`${DOWNLOAD}?${DOWNLOAD_QUERY}`);
    expect(result).toEqual(networkError(`GET ${DOWNLOAD} (CDN follow)`));
    const text = JSON.stringify(result);
    for (const value of ACCESS_VALUES) expect(text).not.toContain(value);
    expect(text).not.toContain('tempauth');
  });

  it('quotes a refused text that is not a URL without its query', async () => {
    expect(await createReadGraph(tokens, failing).fetchUrl(`not a url?tempauth=${ACCESS_VALUES[0]}`)).toEqual(
      err({ type: 'network_error', message: 'fetchUrl rejected: invalid URL not a url' })
    );
  });

  it('names a JSON read by its path and its tier, without the cursor and the search words of its query', async () => {
    const graph = createReadGraph(tokens, failing);
    expect(await graph.get('/me/messages?$search=%22payroll%22&$skiptoken=PAGE-CURSOR')).toEqual(networkError('GET /me/messages'));
    expect(await graph.getElevated('/me/chats?$skiptoken=PAGE-CURSOR')).toEqual(networkError('GET /me/chats (elevated)'));
  });

  it('names a file read by its path, without its query', async () => {
    expect(await createReadGraph(tokens, failing).getBinary('/me/drive/items/i1/content?format=pdf')).toEqual(networkError('GET /me/drive/items/i1/content (binary)'));
  });

  it('names a Teams chat read by its path, without the cursor of its query', async () => {
    expect(await createReadGraph(tokens, failing).teamsChatIc3('/v1/users/ME/conversations/c1/messages?syncState=PAGE-CURSOR')).toEqual(
      networkError('GET /v1/users/ME/conversations/c1/messages (ic3)')
    );
  });

  it('quotes a refused Teams media URL without its query', async () => {
    expect(await createReadGraph(tokens, failing).teamsChatMedia(`https://evil.example/image?tempauth=${ACCESS_VALUES[0]}`)).toEqual(
      err({ type: 'validation_error', message: 'not a Teams media URL (https on *.asm.skype.com or *.asyncgw.teams.microsoft.com): https://evil.example/image' })
    );
  });

  it('names a change by its path, without its query', async () => {
    const graph = createWriteGraph(tokens, failing);
    expect(await graph.delete('/me/drive/items/temp-1?select=PAGE-CURSOR')).toEqual(networkError('DELETE /me/drive/items/temp-1'));
    expect(await graph.patch('/me/messages/m1?$select=PAGE-CURSOR', {})).toEqual(networkError('PATCH /me/messages/m1'));
    expect(await graph.put('/me/drive/root:/a.docx?select=PAGE-CURSOR', new Uint8Array([1]))).toEqual(networkError('PUT /me/drive/root:/a.docx'));
  });
});

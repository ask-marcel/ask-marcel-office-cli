import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import type { Result } from '../domain/result.ts';
import { ok } from '../domain/result.ts';
import type { TeamsRegion } from '../domain/teams-region.ts';
import type { TokenSource } from '../use-cases/ports/token-source.ts';
import type { FetchFn } from './graph-request.ts';
import { toBase64 } from './graph-request.ts';
import type { ReadGraph } from './read-graph.ts';
import { createReadGraph } from './read-graph.ts';

/*
 * The content of a file is never read as a Graph answer. A file with the
 * content type `application/json` is a file: its bytes come back as they are,
 * on the first answer and on the followed download URL. Before, the bytes were
 * parsed, and a `.json` file of 3,193 bytes failed with "unexpected envelope".
 */

const tokens: TokenSource = {
  graphToken: async (tier) => ok(accessTokenUnsafe(`${tier}-token`)),
  guestToken: async () => ok(accessTokenUnsafe('guest-token')),
  substrateToken: async () => ok(accessTokenUnsafe('substrate-token')),
  substrateRegion: async () => ok('emea' as TeamsRegion),
};

const answering = (body: BodyInit, contentType: string): ReadGraph => {
  const fetchFn: FetchFn = async () => new Response(body, { headers: { 'content-type': contentType } });
  return createReadGraph(tokens, fetchFn);
};

const utf8 = (text: string): Uint8Array => new TextEncoder().encode(text);
const asFile = (contentType: string, bytes: Uint8Array): Result<unknown, never> => ok({ contentType, size: bytes.byteLength, base64: toBase64(bytes) });

const SETTINGS = '{\n  "name": "settings",\n  "retries": 3\n}\n';
const CDN = 'https://contoso.sharepoint.com/cdn/settings.json';

describe('the content of a JSON file', () => {
  it('comes back as the bytes of the file when Graph answers them inline', async () => {
    expect(await answering(SETTINGS, 'application/json').getBinary('/me/messages/m1/attachments/a1/$value')).toEqual(asFile('application/json', utf8(SETTINGS)));
  });

  it('comes back as the bytes of the file from the followed download URL', async () => {
    expect(await answering(SETTINGS, 'application/json; charset=utf-8').fetchUrl(CDN)).toEqual(asFile('application/json; charset=utf-8', utf8(SETTINGS)));
  });

  it('keeps a byte order mark and a body that is not valid JSON, byte for byte', async () => {
    const bytes = new Uint8Array([0xef, 0xbb, 0xbf, ...utf8('{ not json')]);
    expect(await answering(bytes, 'application/json').fetchUrl(CDN)).toEqual(asFile('application/json', bytes));
    expect(await answering(bytes, 'APPLICATION/JSON').getBinary('/drives/d1/items/i1/content')).toEqual(asFile('APPLICATION/JSON', bytes));
  });

  it('is not followed when it names a download address: only a redirect of Graph gives one', async () => {
    const lure = '{"@microsoft.graph.downloadUrl":"https://lure.sharepoint.com/other.bin"}';
    const requested: string[] = [];
    const fetchFn: FetchFn = async (url) => {
      requested.push(url);
      return new Response(lure, { headers: { 'content-type': 'application/json' } });
    };
    const graph = createReadGraph(tokens, fetchFn);
    expect(await graph.getBinary('/me/messages/m1/attachments/a1/$value')).toEqual(asFile('application/json', utf8(lure)));
    expect(await graph.fetchUrl(CDN)).toEqual(asFile('application/json', utf8(lure)));
    expect(requested).toEqual(['https://graph.microsoft.com/v1.0/me/messages/m1/attachments/a1/$value', CDN]);
  });
});

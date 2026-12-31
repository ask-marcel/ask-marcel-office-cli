import { describe, expect, it } from 'bun:test';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import { fakeReadGraph } from '../test-helpers/read-graph-fake.ts';
import { readGraphOf } from '../use-cases/commands/command-graph.ts';
import type { FetchUrlOptions, ReadGraph } from '../use-cases/ports/graph.ts';
import type { TokenError, TokenSource } from '../use-cases/ports/token-source.ts';
import type { FetchFn } from './graph-request.ts';
import { createReadGraph } from './read-graph.ts';

// One byte of a file, to see if its download is allowed. It must never bring
// the whole file, and only a 206 is a yes.

const FILE = 'https://contoso-my.sharepoint.com/_layouts/15/download.aspx?tempauth=eyJinvented';
const denied = async (): Promise<Result<never, TokenError>> => err({ type: 'auth_failed', message: 'no token is needed here' });
const noTokens: TokenSource = { graphToken: denied, guestToken: denied, substrateToken: denied, substrateRegion: denied };

type Sent = { readonly url: string; readonly range: string | null };

const graphAnswering = (response: () => Response | Promise<Response>, sent: Sent[] = []): ReadGraph => {
  const fetchFn = (async (url: string, init?: RequestInit) => {
    sent.push({ url, range: new Headers(init?.headers).get('range') });
    return response();
  }) as unknown as FetchFn;
  return readGraphOf(createReadGraph(noTokens, fetchFn));
};

describe('the first byte of a file', () => {
  it('is asked with a range, and a 206 is the yes', async () => {
    const sent: Sent[] = [];
    expect(await graphAnswering(() => new Response('x', { status: 206 }), sent).fetchUrl(FILE, { firstByteOnly: true })).toEqual(ok({ firstByte: true }));
    expect(sent).toEqual([{ url: FILE, range: 'bytes=0-0' }]);
  });

  it('is not a yes for any other status, and the error does not repeat the secret of the address', async () => {
    for (const status of [200, 204, 401, 403, 404, 416, 500]) {
      const refused = await graphAnswering(() => new Response(null, { status })).fetchUrl(FILE, { firstByteOnly: true });
      expect(refused).toMatchObject({ ok: false, error: { type: 'api_error', status, code: 'first_byte_not_given' } });
      expect(JSON.stringify(refused)).not.toContain('tempauth');
    }
  });

  it('does not read the file when the server ignores the range', async () => {
    const seen = { cancelled: false };
    const body = new ReadableStream({
      cancel: () => {
        seen.cancelled = true;
      },
    });
    await graphAnswering(() => new Response(body, { status: 200 })).fetchUrl(FILE, { firstByteOnly: true });
    expect(seen.cancelled).toBe(true);
  });

  it('is an error when the connection fails, and goes to a Microsoft host only', async () => {
    const sent: Sent[] = [];
    const broken = graphAnswering(() => Promise.reject(new Error('down')), sent);
    expect(await broken.fetchUrl(FILE, { firstByteOnly: true })).toMatchObject({ ok: false, error: { type: 'network_error' } });
    expect(await broken.fetchUrl('https://evil.example/x', { firstByteOnly: true })).toMatchObject({ ok: false, error: { type: 'network_error' } });
    expect(sent).toHaveLength(1);
  });

  it('is not asked in a normal download', async () => {
    const sent: Sent[] = [];
    const graph = graphAnswering(() => new Response('abc', { headers: { 'content-type': 'text/plain' } }), sent);
    expect((await graph.fetchUrl(FILE)).ok).toBe(true);
    expect((await graph.fetchUrl(FILE, {})).ok).toBe(true);
    expect(sent.map(({ range }) => range)).toEqual([null, null]);
  });

  it('keeps its option through the read view of a graph, and adds none', async () => {
    const calls: Array<ReadonlyArray<string | FetchUrlOptions | undefined>> = [];
    const graph = readGraphOf(
      fakeReadGraph({
        fetchUrl: async (...args) => {
          calls.push(args);
          return ok({});
        },
      })
    );
    await graph.fetchUrl(FILE, { firstByteOnly: true });
    await graph.fetchUrl(FILE);
    expect(calls).toEqual([[FILE, { firstByteOnly: true }], [FILE]]);
  });
});

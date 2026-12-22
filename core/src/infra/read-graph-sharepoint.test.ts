import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '../domain/access-token.ts';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { SharePointHost } from '../domain/sharepoint-host.ts';
import { sharePointHostUnsafe } from '../domain/sharepoint-host.ts';
import type { ReadGraph, SharePointApiPath } from '../use-cases/ports/graph.ts';
import type { SharePointTokenSource } from '../use-cases/ports/sharepoint-token-source.ts';
import type { TokenError, TokenSource } from '../use-cases/ports/token-source.ts';
import { readGraphOf } from '../use-cases/commands/command-graph.ts';
import type { FetchFn, GraphError } from './graph-request.ts';
import { createReadGraph } from './read-graph.ts';

/*
 * The SharePoint `_api` read of the read graph: one bearer for each host, one
 * replay past a refused token, and errors that quote nothing SharePoint wrote.
 */

const HOST = sharePointHostUnsafe('contoso-my.sharepoint.com');
const LIST = '/_api/v2.1/drives/b!AAAA/items/01AAAA/media/transcripts';
const SECRET = 'https://contoso-my.sharepoint.com/download.aspx?tempauth=eyJleaked-secret';

const noTokens: TokenSource = {
  graphToken: async () => err({ type: 'auth_failed', message: 'not a graph read' }),
  guestToken: async () => err({ type: 'auth_failed', message: 'not a graph read' }),
  substrateToken: async () => err({ type: 'auth_failed', message: 'not a graph read' }),
  substrateRegion: async () => err({ type: 'auth_failed', message: 'not a graph read' }),
};

type Ask = { readonly host: string; readonly rejected?: AccessToken };

// Mints `minted-1`, `minted-2`, ... and records each ask.
const minting = (asked: Ask[], failsAt = 0): SharePointTokenSource => ({
  sharePointToken: async (host, options): Promise<Result<AccessToken, TokenError>> => {
    asked.push({ host, ...(options?.rejected === undefined ? {} : { rejected: options.rejected }) });
    if (asked.length === failsAt) return err({ type: 'auth_failed', message: 'Run login.', code: 'secondary_token_unavailable' });
    return ok(accessTokenUnsafe(`minted-${asked.length}`));
  },
});

type Sent = { readonly url: string; readonly authorization: string | null; readonly redirect?: string; readonly deadline: boolean };

const answering = (sent: Sent[], ...answers: ReadonlyArray<Response>): FetchFn => {
  const queue = [...answers];
  return async (url, init) => {
    sent.push({ url, authorization: new Headers(init?.headers).get('authorization'), redirect: init?.redirect, deadline: init?.signal instanceof AbortSignal });
    return queue.shift() ?? new Response('no more answers', { status: 599 });
  };
};

const read = async (fetchFn: FetchFn, tokens: SharePointTokenSource, kind: 'json' | 'text' = 'json', path: SharePointApiPath = LIST): Promise<Result<unknown, GraphError>> => {
  const graph = createReadGraph(noTokens, fetchFn, tokens);
  if (graph.getSharePoint === undefined) throw new Error('the graph has no SharePoint reader');
  return graph.getSharePoint(HOST, path, kind);
};

const refusal = (status: number, code: string, headers: Record<string, string> = {}): Response => Response.json({ error: { code, message: `see ${SECRET}` } }, { status, headers });

describe('a read of a SharePoint host with a SharePoint token', () => {
  it('signs the request with the token of that host, with a deadline and with no redirect followed, and answers the JSON', async () => {
    const [asked, sent]: [Ask[], Sent[]] = [[], []];
    expect(await read(answering(sent, Response.json({ value: [] })), minting(asked))).toEqual(ok({ value: [] }));
    expect(asked).toEqual([{ host: HOST }]);
    expect(sent).toEqual([{ url: `https://contoso-my.sharepoint.com${LIST}`, authorization: 'Bearer minted-1', redirect: 'manual', deadline: true }]);
  });

  it('answers the text as SharePoint sent it, a JSON text included', async () => {
    const body = '{ "entries":  [] }';
    expect(await read(answering([], new Response(body)), minting([]), 'text')).toEqual(ok(body));
  });

  it('sends a request refused with a 401 once more, with a token minted past the refused one', async () => {
    const [asked, sent]: [Ask[], Sent[]] = [[], []];
    expect(await read(answering(sent, refusal(401, 'unauthenticated'), Response.json({ id: 1 })), minting(asked))).toEqual(ok({ id: 1 }));
    expect(asked).toEqual([{ host: HOST }, { host: HOST, rejected: accessTokenUnsafe('minted-1') }]);
    expect(sent.map((request) => request.authorization)).toEqual(['Bearer minted-1', 'Bearer minted-2']);
  });

  it('answers the second 401 and sends no third request', async () => {
    const sent: Sent[] = [];
    const result = await read(answering(sent, refusal(401, 'unauthenticated'), refusal(401, 'unauthenticated')), minting([]));
    expect(result).toMatchObject({ ok: false, error: { type: 'api_error', status: 401, code: 'unauthenticated' } });
    expect(sent).toHaveLength(2);
  });

  it('answers a 403, a 404 and a 429 at once, with the code and the wait that SharePoint gives', async () => {
    for (const [status, code] of [
      [403, 'accessDenied'],
      [404, 'itemNotFound'],
    ] as const) {
      const sent: Sent[] = [];
      expect(await read(answering(sent, refusal(status, code)), minting([]))).toMatchObject({ ok: false, error: { type: 'api_error', status, code } });
      expect(sent).toHaveLength(1);
    }
    const throttled = await read(answering([], refusal(429, 'activityLimitReached', { 'retry-after': '7' })), minting([]));
    expect(throttled).toMatchObject({ ok: false, error: { status: 429, retryAfterSeconds: 7 } });
  });

  it('names the status, the code and the path of an error, and quotes nothing else of the answer', async () => {
    const result = await read(answering([], refusal(403, 'accessDenied')), minting([]), 'text', `${LIST}/t-en/streamContent?format=json`);
    expect(result).toEqual(err({ type: 'api_error', status: 403, code: 'accessDenied', message: `SharePoint answered HTTP 403 (accessDenied) to GET ${LIST}/t-en/streamContent` }));
  });

  it('drops a code that is not one word, so a sentence of SharePoint never passes as a code', async () => {
    for (const code of [`-1, ${SECRET}`, `accessDenied ${SECRET}`, 'a'.repeat(65)]) {
      const result = await read(answering([], refusal(500, code)), minting([]));
      expect(result).toEqual(err({ type: 'api_error', status: 500, message: `SharePoint answered HTTP 500 to GET ${LIST}` }));
    }
  });

  it('keeps the status of a refusal whose body is JSON but not an object', async () => {
    for (const body of ['null', '"no"', '7']) {
      const result = await read(answering([], new Response(body, { status: 403 })), minting([]));
      expect(result).toEqual(err({ type: 'api_error', status: 403, message: `SharePoint answered HTTP 403 to GET ${LIST}` }));
    }
  });

  it('refuses a redirect and does not give its address, which can hold a download secret', async () => {
    const result = await read(answering([], new Response(null, { status: 302, headers: { location: SECRET } })), minting([]));
    expect(result).toEqual(
      err({ type: 'api_error', status: 302, code: 'sharepoint_redirect_refused', message: `SharePoint answered HTTP 302 (sharepoint_redirect_refused) to GET ${LIST}` })
    );
  });

  it('says that an answer is not JSON and quotes nothing of it', async () => {
    const result = await read(answering([], new Response(`<a href="${SECRET}">`)), minting([]));
    expect(result).toEqual(err({ type: 'api_error', status: 502, code: 'sharepoint_unreadable_answer', message: `SharePoint answered GET ${LIST} with a body that is not JSON.` }));
  });

  it('reports a request that passed its deadline by its path only', async () => {
    const late: FetchFn = async () => {
      throw new DOMException('late', 'TimeoutError');
    };
    const result = await read(late, minting([]), 'text', `${LIST}/t-en/streamContent?format=vtt`);
    if (result.ok) throw new Error('expected an error');
    expect(result.error.type).toBe('network_error');
    expect(result.error.message).toContain(`request timed out after 60s (GET ${LIST}/t-en/streamContent (SharePoint))`);
  });

  it('gives the failure of the token source with its code, on the first ask and on the replay', async () => {
    const failure: Result<never, GraphError> = err({ type: 'auth_failed', message: 'Run login.', code: 'secondary_token_unavailable' });
    const sent: Sent[] = [];
    expect(await read(answering(sent), minting([], 1))).toEqual(failure);
    expect(sent).toEqual([]);
    expect(await read(answering(sent, refusal(401, 'unauthenticated')), minting([], 2))).toEqual(failure);
    expect(sent).toHaveLength(1);
  });

  it('refuses a host that is not a SharePoint host before it asks for a token', async () => {
    const asked: Ask[] = [];
    const graph = createReadGraph(noTokens, answering([]), minting(asked));
    for (const host of ['evil.example', 'contoso.sharepoint.com.evil.example', 'contoso.sharepoint.com:8443']) {
      const result = await graph.getSharePoint?.(sharePointHostUnsafe(host), LIST, 'json');
      expect(result).toEqual(err({ type: 'validation_error', message: 'not a SharePoint host (one name, then .sharepoint.com), so no token was asked for' }));
    }
    expect(asked).toEqual([]);
  });
});

describe('the SharePoint reader of a graph', () => {
  it('is absent from a graph that is built with no SharePoint token source, and from the view of that graph', () => {
    const graph = createReadGraph(noTokens, answering([]));
    expect(Object.keys(graph)).not.toContain('getSharePoint');
    expect(Object.keys(readGraphOf(graph))).not.toContain('getSharePoint');
  });

  it("is in the view a read command gets, and calls the graph's own member, on a graph whose members read `this`", async () => {
    const own = {
      ...createReadGraph(noTokens, answering([])),
      seen: [] as string[],
      async getSharePoint(host: SharePointHost, path: string, kind: 'json' | 'text') {
        this.seen.push(`${host} ${path} ${kind}`);
        return ok('from the graph');
      },
    } satisfies ReadGraph & { seen: string[] };
    expect(await readGraphOf(own).getSharePoint?.(HOST, '/_api/x', 'text')).toEqual(ok('from the graph'));
    expect(own.seen).toEqual(['contoso-my.sharepoint.com /_api/x text']);
  });
});

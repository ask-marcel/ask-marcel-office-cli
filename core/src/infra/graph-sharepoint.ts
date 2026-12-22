import type { AccessToken } from '../domain/access-token.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { SharePointHost } from '../domain/sharepoint-host.ts';
import { parseSharePointHost } from '../domain/sharepoint-host.ts';
import type { SharePointApiPath, SharePointBody } from '../use-cases/ports/graph.ts';
import type { SharePointTokenSource } from '../use-cases/ports/sharepoint-token-source.ts';
import type { FetchFn, GraphError } from './graph-request.ts';
import { apiErrorFrom, asAuthFailure, wrapNetworkError } from './graph-request.ts';
import { REQUEST_TIMEOUT_MS, requestTarget } from './network-error.ts';

/*
 * The SharePoint `_api` read of the read graph (read-graph.ts), for what Graph
 * does not have: the transcripts of a meeting recording. It reads only.
 *
 * SharePoint answers can hold a download URL with a secret in it (`tempauth`).
 * So an error names the status, the code and the path of our own request, and
 * quotes nothing else that SharePoint wrote. A redirect is not followed: its
 * address can hold the same secret, and the bearer is for one host only.
 */

type SharePointReader = { readonly getSharePoint: (host: SharePointHost, path: SharePointApiPath, body: SharePointBody) => Promise<Result<unknown, GraphError>> };

// A code is one word. A sentence in its place could quote the request.
const ONE_WORD = /^\w{1,64}$/;

const refusal = (path: string, status: number, code: string | undefined, retryAfterSeconds?: number): GraphError => {
  const named = code === undefined ? '' : ` (${code})`;
  return {
    type: 'api_error',
    status,
    message: `SharePoint answered HTTP ${status}${named} to GET ${requestTarget(path)}`,
    ...(code === undefined ? {} : { code }),
    ...(retryAfterSeconds === undefined ? {} : { retryAfterSeconds }),
  };
};

const refusalOf = async (res: Response, path: string, url: string): Promise<GraphError> => {
  if (res.status < 400) return refusal(path, res.status, 'sharepoint_redirect_refused');
  const answer = await apiErrorFrom(res, url);
  const code = answer.code !== undefined && ONE_WORD.test(answer.code) ? answer.code : undefined;
  return refusal(path, res.status, code, answer.type === 'api_error' ? answer.retryAfterSeconds : undefined);
};

// The runtime's own parse error quotes a piece of the text, so it is not used.
const parsedJson = (text: string, path: string): Result<unknown, GraphError> => {
  try {
    return ok(JSON.parse(text));
  } catch {
    return err({ type: 'api_error', status: 502, code: 'sharepoint_unreadable_answer', message: `SharePoint answered GET ${requestTarget(path)} with a body that is not JSON.` });
  }
};

const createSharePointReader = (tokens: SharePointTokenSource, fetchFn: FetchFn): SharePointReader => {
  const attempt = async (host: SharePointHost, url: string, rejected?: AccessToken): Promise<Result<{ readonly response: Response; readonly token: AccessToken }, GraphError>> => {
    const token = await tokens.sharePointToken(host, rejected === undefined ? undefined : { rejected });
    if (!token.ok) return err(asAuthFailure(token.error));
    const headers = { Authorization: `Bearer ${token.value}`, accept: 'application/json, text/vtt, */*' };
    return ok({ response: await fetchFn(url, { method: 'GET', headers, redirect: 'manual', signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS) }), token: token.value });
  };

  // A 401 sends the request once more with a token minted past the refused one,
  // as the chat substrate does (graph-substrate.ts); any other answer stands.
  const send = async (host: SharePointHost, url: string): Promise<Result<Response, GraphError>> => {
    const first = await attempt(host, url);
    if (!first.ok) return first;
    if (first.value.response.status !== 401) return ok(first.value.response);
    const replay = await attempt(host, url, first.value.token);
    return replay.ok ? ok(replay.value.response) : replay;
  };

  return {
    getSharePoint: async (host, path, body) => {
      // The host receives a bearer, so a cast does not get past this check.
      const checked = parseSharePointHost(host);
      if (!checked.ok) return err({ type: 'validation_error', message: 'not a SharePoint host (one name, then .sharepoint.com), so no token was asked for' });
      const url = `https://${checked.value}${path}`;
      try {
        const sent = await send(checked.value, url);
        if (!sent.ok) return sent;
        if (!sent.value.ok) return err(await refusalOf(sent.value, path, url));
        const text = await sent.value.text();
        return body === 'json' ? parsedJson(text, path) : ok(text);
      } catch (e: unknown) {
        return err(wrapNetworkError(e, 'GET', `${requestTarget(path)} (SharePoint)`, 'json'));
      }
    },
  };
};

export { createSharePointReader };

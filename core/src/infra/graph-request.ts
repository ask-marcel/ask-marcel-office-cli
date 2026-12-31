import { EMPTY_ERROR_RETRY_ADVICE } from '../domain/retry-advice.ts';
import type { AccessToken } from '../domain/access-token.ts';
import type { GraphError } from '../domain/graph-error.ts';
import type { Result } from '../domain/result.ts';
import { err, ok } from '../domain/result.ts';
import type { TenantId } from '../domain/tenant-id.ts';
import type { FetchUrlOptions } from '../use-cases/ports/graph.ts';
import type { TokenError, TokenSource } from '../use-cases/ports/token-source.ts';
import type { HttpMethod, TimeoutTier } from './network-error.ts';
import { REQUEST_TIMEOUT_MS, networkErrorMessage, requestTarget, timeoutLabelFor, timeoutMsFor } from './network-error.ts';

/*
 * The private request core the read graph (read-graph.ts) and the write graph
 * (write-graph.ts) are built on: error shaping, signing, the 401 replay, and
 * the GET shapes both use. It holds no method that changes the tenant, so a
 * build that imports only the read graph carries no write code (package split,
 * D9; scripts/check-read-bundle.ts checks it).
 */

type FetchFn = (url: string, init?: RequestInit) => Promise<Response>;

// Who signs a Graph request: the Teams web client token, the elevated one, or
// a partner tenant's guest token.
type GraphTier = 'basic' | 'elevated' | { readonly guest: TenantId };

// A request `send` signs. Each attempt gets its own deadline, so a replay has
// the full budget.
type SignedRequest = {
  readonly method: HttpMethod;
  readonly headers?: Readonly<Record<string, string>>;
  readonly body?: BodyInit;
  readonly redirect?: RequestRedirect;
  readonly timeoutMs: number;
};

type JsonRequest = {
  readonly body?: unknown;
  readonly extraHeaders?: Readonly<Record<string, string>>;
  // How a success is read; JSON by default.
  readonly readBody?: (res: Response) => Promise<unknown>;
  // The Graph root the path is under; v1.0 by default.
  readonly root?: string;
};

type GraphRequestCore = {
  // One request signed for the tier, with the tier's 401 replay.
  readonly send: (tier: GraphTier, url: string, request: SignedRequest) => Promise<Result<Response, GraphError>>;
  // A JSON request to Graph v1.0: the body read from a success, or the error.
  readonly json: (tier: GraphTier, method: HttpMethod, path: string, request?: JsonRequest) => Promise<Result<unknown, GraphError>>;
  // A content GET: the redirect target, or the bytes inlined.
  readonly getBinary: (tier: GraphTier, path: string) => Promise<Result<unknown, GraphError>>;
  // An unsigned GET of a Microsoft CDN URL.
  readonly fetchUrl: (url: string, options?: FetchUrlOptions) => Promise<Result<unknown, GraphError>>;
};

const GRAPH_ROOT = 'https://graph.microsoft.com/v1.0';

const ALLOWED_FETCH_URL_HOSTS: ReadonlyArray<RegExp> = [
  /\.sharepoint\.com$/i,
  /\.onedrive\.com$/i,
  /\.live\.com$/i,
  /\.officeapps\.live\.com$/i,
  /\.1drv\.com$/i,
  /^graph\.microsoft\.com$/i,
  /\.svc\.ms$/i,
];

const isAllowedFetchUrlHost = (host: string): boolean => ALLOWED_FETCH_URL_HOSTS.some((re) => re.test(host));

const isText = (contentType: string | null): boolean => {
  if (contentType === null) return false;
  const lower = contentType.toLowerCase();
  return lower.startsWith('text/') || lower.includes('+xml') || lower.includes('application/xml') || lower.includes('application/javascript');
};

// No text is built letter by letter: that took about 38 bytes of memory for each byte of a file. The buffer is only looked
// at, not copied, and the offset keeps a view into a larger buffer right.
const toBase64 = (bytes: Uint8Array): string => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('base64');

// Collapses the per-catch boilerplate that previously repeated across 8 sites:
// each catch had to manually format the label and pick the right timeout-tier
// constant. Putting both pieces here makes the binary-vs-json choice explicit
// at every call site without leaking the timeout-label strings outwards.
const wrapNetworkError = (e: unknown, method: HttpMethod, label: string, tier: TimeoutTier): GraphError => ({
  type: 'network_error',
  message: networkErrorMessage(e, `${method} ${label}`, timeoutLabelFor(tier)),
});

type GraphErrorBody = {
  readonly error?: {
    readonly code?: string;
    readonly message?: string;
    // Microsoft Graph uses lowercase `innererror`; SharePoint streamContent
    // (the CDN that hosts /drives/{}/items/{}/versions/{}/content) uses
    // camelCase `innerError`. Tolerate both so the inner code survives.
    readonly innererror?: { readonly code?: string };
    readonly innerError?: { readonly code?: string };
  };
};

const emptyOnJsonFailure = (): GraphErrorBody => ({});

// Graph occasionally returns `{error: {code: "UnknownError",
// message: ""}}` as a transient backend glitch. Without context the LLM sees
// "UnknownError: " (or just "UnknownError") and has nothing to act on. Detect
// the empty-message case and rewrite to a clear "retry / capture" hint.
const looksEmpty = (s: string | undefined): boolean => s === undefined || s.trim() === '';

// Graph's `Missing scope permissions` 403 inlines the
// caller's entire granted-scope list (~30 scopes, 700+ chars) into the error
// message. The trailing "Scopes on the request 'X,Y,Z,...'" is noise — the
// LLM only needs the *required* scope name(s) to know what's missing.
// Strip the granted-list suffix and replace with a pointer at status.
const SCOPE_DUMP_PATTERN = /^(.*Missing scope permissions[^.]*\.\s*API requires one of '[^']+'\.)\s*Scopes on the request '[^']*'.*$/i;

const truncateScopeDump = (message: string): string => {
  const match = SCOPE_DUMP_PATTERN.exec(message);
  if (match === null) return message;
  return `${match[1]} Run \`{auth-bin} status\` to see granted scopes, or \`{bin} help-json | jq '.commands[] | select(.name=="<cmd>") | .scopesRequired'\` to see what a given command requires.`;
};

// HTTP/2 servers (chatsvcagg, Kestrel-fronted Teams substrates) routinely
// answer non-2xx with content-length: 0 AND an empty statusText. With no JSON
// error body to format AND no statusText to fall back to, the previous
// implementation surfaced `message: ''` — the CLI then printed bare `error: `
// with nothing after, leaving the LLM consumer no signal to act on. Synthesize
// a `HTTP <status> @ <pathname>` line so the failure is at least diagnosable.
const synthesizeEmptyBodyMessage = (status: number, url: string): string =>
  `HTTP ${status} with no error body (path: ${new URL(url).pathname}; the endpoint may have moved — see the command's "best-effort" note in --help)`;

// when an `ErrorInvalidIdMalformed`
// happens against a `/mailFolders/` URL, surface a more specific code so
// the presenter's hint table can recommend the well-known folder names
// (inbox, sentitems, drafts, …) instead of the generic "use a list-*
// command" advice. The Graph error message itself doesn't carry the URL,
// so the URL → code suffix happens here at the infra boundary where the
// URL IS still in scope (`res.url` / `fallbackUrl`). Pattern is the same
// idea as `asSubstrateError` but for path-aware error refinement.
const contextualizeCode = (code: string | undefined, url: string): string | undefined => {
  if (code !== 'ErrorInvalidIdMalformed' && code !== 'InvalidIdMalformed') return code;
  if (!url.includes('/mailFolders/') && !url.includes('mailFolders%2F')) return code;
  return `${code}_mailFolders`;
};

// RFC 9110 `Retry-After`: Graph (and its Azure front-ends) answer 429 / 503
// with a delta-seconds integer naming how long to wait before retrying. We
// surface it as `retryAfterSeconds` so a caller orchestrating tenant-scale
// crawls can honor the server's interval instead of guessing a backoff (and
// risk being re-throttled). The alternate HTTP-date form is intentionally not
// parsed — it would need a clock and Graph does not use it for throttling;
// when the header is absent or non-numeric the field is omitted and the caller
// falls back to its own backoff. `0` is a valid "retry immediately" hint, so
// the guard on the value is `!== undefined`, never truthiness.
const parseRetryAfter = (header: string | null): number | undefined => {
  if (header === null) return undefined;
  const trimmed = header.trim();
  if (!/^\d+$/.test(trimmed)) return undefined;
  return Number(trimmed);
};

// The `retryAfterSeconds` field, present only when the header names a whole number.
const retryField = (res: Response): { readonly retryAfterSeconds?: number } => {
  const retryAfterSeconds = parseRetryAfter(res.headers.get('retry-after'));
  return retryAfterSeconds === undefined ? {} : { retryAfterSeconds };
};

// The most specific code of the error body: the inner code, in either casing, else the outer one.
const errorTag = (body: GraphErrorBody): string | undefined => body.error?.innererror?.code ?? body.error?.innerError?.code ?? body.error?.code;

// The message of an error with no tag: Graph's message, else the status text, else a synthesized line.
const fallbackMessage = (message: string | undefined, res: Response, url: string): string => {
  if (typeof message === 'string' && message !== '') return message;
  if (res.statusText !== '') return res.statusText;
  return synthesizeEmptyBodyMessage(res.status, url);
};

// A body can be the JSON `null`, which has no error to read.
const errorBodyOf = async (res: Response): Promise<GraphErrorBody> => ((await res.json().catch(emptyOnJsonFailure)) ?? {}) as GraphErrorBody;

const apiErrorFrom = async (res: Response, fallbackUrl: string): Promise<GraphError> => {
  const retry = retryField(res);
  const errBody = await errorBodyOf(res);
  const tag = errorTag(errBody);
  const message = errBody.error?.message;
  // surface the Graph error code as a structured field
  // so LLM consumers can branch on `errorCode === "itemNotFound"` etc.
  // instead of substring-matching the human message.
  const rawCode = typeof tag === 'string' && tag !== '' ? tag : undefined;
  // `res.url` is empty when the Response was constructed manually (Bun's
  // fakeFetch test pattern) — fall back to the URL the caller just hit.
  const effectiveUrl = res.url !== '' ? res.url : fallbackUrl;
  const code = contextualizeCode(rawCode, effectiveUrl);
  const codeField = code ? { code } : {};

  if (rawCode === 'UnknownError' && looksEmpty(message)) {
    return {
      type: 'api_error',
      status: res.status,
      message: `UnknownError: (Graph returned an empty error body — likely a transient backend glitch${EMPTY_ERROR_RETRY_ADVICE} If persistent, capture the failing request URL + body and report.)`,
      code: 'UnknownError',
      ...retry,
    };
  }

  // Some Graph endpoints (Planner is the canonical case) return a non-empty
  // outer error block but with `code: ""`. The previous code would format
  // that as `: <message>` — leading colon, no prefix — which the v1.0.0 audit
  // §2.7 flagged as malformed. Only prepend the tag if it's actually a
  // non-empty string.
  if (rawCode !== undefined && typeof message === 'string') {
    return { type: 'api_error', status: res.status, message: truncateScopeDump(`${rawCode}: ${message}`), ...codeField, ...retry };
  }
  return { type: 'api_error', status: res.status, message: truncateScopeDump(fallbackMessage(message, res, effectiveUrl)), ...codeField, ...retry };
};

// Carry the auth layer's machine-readable code (e.g. the secondary-token
// fail-fast) through to the envelope's `errorCode` so an agent can branch on
// it without substring-matching the message.
const asAuthFailure = (error: TokenError): GraphError => {
  const message = error.type === 'auth_cancelled' ? 'Auth cancelled' : error.message;
  const code = error.type === 'auth_failed' ? error.code : undefined;
  return { type: 'auth_failed', message, ...(code ? { code } : {}) };
};

// The two codes Graph gives a token it no longer takes. A 401 with any other
// code is an answer, not a dead token: `invalidAudienceUri` (a partner-tenant
// file read on a home token) refuses every token of the tier, however fresh.
const DEAD_TOKEN_CODES: ReadonlySet<string> = new Set(['InvalidAuthenticationToken', 'TokenExpired']);

// Read from a copy, so the caller can still read the answer itself.
const refusesTheToken = async (res: Response, url: string): Promise<boolean> => {
  if (res.status !== 401) return false;
  const answer = await apiErrorFrom(res.clone(), url);
  return DEAD_TOKEN_CODES.has(answer.code ?? '');
};

// The network-error label names the tier a JSON request was signed for.
const tierLabel = (tier: GraphTier): string => {
  if (tier === 'basic') return '';
  return tier === 'elevated' ? ' (elevated)' : ` (guest ${tier.guest})`;
};

// Every bearer comes from the token source, which knows the tiers; the core
// only signs requests with them.
const createGraphRequestCore = (tokens: TokenSource, fetchFn: FetchFn): GraphRequestCore => {
  const tokenFor = (tier: GraphTier, rejected?: AccessToken): Promise<Result<AccessToken, TokenError>> => {
    if (tier === 'basic') return tokens.graphToken('basic', { rejected });
    if (tier === 'elevated') return tokens.graphToken('elevated');
    return tokens.guestToken(tier.guest, { rejected });
  };

  const sendWith = (token: AccessToken, url: string, request: SignedRequest): Promise<Response> =>
    fetchFn(url, {
      method: request.method,
      headers: { Authorization: `Bearer ${token}`, ...request.headers },
      signal: AbortSignal.timeout(request.timeoutMs),
      body: request.body,
      redirect: request.redirect,
    });

  // The basic and guest tiers replay a request whose token Graph refused, once,
  // with a token the source mints past the refused one (package split, per-tier
  // policy). When the source has no other token, the refusal stands as it is.
  // Elevated has no refresh token, so it never replays.
  const send = async (tier: GraphTier, url: string, request: SignedRequest): Promise<Result<Response, GraphError>> => {
    const token = await tokenFor(tier);
    if (!token.ok) return err(asAuthFailure(token.error));
    const response = await sendWith(token.value, url, request);
    if (tier === 'elevated' || !(await refusesTheToken(response, url))) return ok(response);
    const fresh = await tokenFor(tier, token.value);
    if (!fresh.ok) return err(asAuthFailure(fresh.error));
    return ok(fresh.value === token.value ? response : await sendWith(fresh.value, url, request));
  };

  const json = async (tier: GraphTier, method: HttpMethod, path: string, request: JsonRequest = {}): Promise<Result<unknown, GraphError>> => {
    const url = `${request.root ?? GRAPH_ROOT}${path}`;
    try {
      const sent = await send(tier, url, {
        method,
        headers: { 'content-type': 'application/json', ...request.extraHeaders },
        timeoutMs: REQUEST_TIMEOUT_MS,
        ...(request.body === undefined ? {} : { body: JSON.stringify(request.body) }),
      });
      if (!sent.ok) return sent;
      if (!sent.value.ok) return err(await apiErrorFrom(sent.value, url));
      return ok(await (request.readBody ?? ((res: Response): Promise<unknown> => res.json()))(sent.value));
    } catch (e: unknown) {
      return err(wrapNetworkError(e, method, `${requestTarget(path)}${tierLabel(tier)}`, 'json'));
    }
  };

  // The content of a file: text with its UTF-8 size, and anything else base64.
  // It is never parsed as a Graph answer: a file with the content type
  // `application/json` is a file, and its bytes come back as they are. The one
  // download address a file read can give is the redirect of Graph (`getBinary`).
  // `size` is documented as the byte count of the source.
  // JS strings are UTF-16 — `.length` counts code units, NOT UTF-8 bytes — so a
  // file with multi-byte chars (any non-ASCII) reported a `size` smaller than
  // the actual byte count an `--output-path` write produced. Use the encoded
  // byte length so envelope `size` matches the disk size.
  const inlined = async (res: Response): Promise<unknown> => {
    const contentType = res.headers.get('content-type');
    if (isText(contentType)) {
      const text = await res.text();
      return { contentType: contentType ?? 'text/plain', size: new TextEncoder().encode(text).byteLength, text };
    }
    const buffer = await res.arrayBuffer();
    return { contentType: contentType ?? 'application/octet-stream', size: buffer.byteLength, base64: toBase64(new Uint8Array(buffer)) };
  };

  const getBinary = async (tier: GraphTier, path: string): Promise<Result<unknown, GraphError>> => {
    const url = `${GRAPH_ROOT}${path}`;
    try {
      // The byte budget, not the JSON one: `/content` answers a quick 302, but
      // an attachment's `$value` streams the whole file from Graph itself.
      const sent = await send(tier, url, { method: 'GET', redirect: 'manual', timeoutMs: timeoutMsFor('binary') });
      if (!sent.ok) return sent;
      const res = sent.value;
      if (res.status >= 300 && res.status < 400) {
        const location = res.headers.get('location');
        if (location !== null) return ok({ '@microsoft.graph.downloadUrl': location });
      }
      if (!res.ok) return err(await apiErrorFrom(res, url));
      return ok(await inlined(res));
    } catch (e: unknown) {
      return err(wrapNetworkError(e, 'GET', `${requestTarget(path)} (binary)`, 'binary'));
    }
  };

  // The answer to a request for one byte. The body is not read: a server that
  // ignores the range would send the whole file.
  const onlyFirstByte = async (res: Response, url: string): Promise<Result<unknown, GraphError>> => {
    await res.body?.cancel();
    if (res.status === 206) return ok({ firstByte: true });
    return err({ type: 'api_error', status: res.status, code: 'first_byte_not_given', message: `the server did not answer with the first byte: GET ${requestTarget(url)}` });
  };

  const fetchUrl = async (url: string, options: FetchUrlOptions = {}): Promise<Result<unknown, GraphError>> => {
    let host: string;
    try {
      host = new URL(url).host;
    } catch {
      return err({ type: 'network_error', message: `fetchUrl rejected: invalid URL ${requestTarget(url)}` });
    }
    if (!isAllowedFetchUrlHost(host)) {
      return err({ type: 'network_error', message: `fetchUrl rejected: host ${host} not in Microsoft allow-list` });
    }

    try {
      const res = await fetchFn(url, {
        method: 'GET',
        headers: { accept: 'text/html, application/xhtml+xml, application/xml;q=0.9, */*;q=0.8', ...(options.firstByteOnly === true ? { range: 'bytes=0-0' } : {}) },
        signal: AbortSignal.timeout(timeoutMsFor('binary')),
      });
      if (options.firstByteOnly === true) return await onlyFirstByte(res, url);
      if (!res.ok) return err(await apiErrorFrom(res, url));
      return ok(await inlined(res));
    } catch (e: unknown) {
      return err(wrapNetworkError(e, 'GET', `${requestTarget(url)} (CDN follow)`, 'binary'));
    }
  };

  return { send, json, getBinary, fetchUrl };
};

export { apiErrorFrom, asAuthFailure, createGraphRequestCore, GRAPH_ROOT, isAllowedFetchUrlHost, toBase64, wrapNetworkError };
export type { FetchFn, GraphError, GraphRequestCore, GraphTier };

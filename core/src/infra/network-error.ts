/*
 * Shared network-error formatting for HTTP adapters.
 *
 * The two-tier timeout, the human-readable labels, and the
 * `networkErrorMessage` string formatter are reused by every HTTP-port
 * adapter (graph-client, teams-client, future siblings). Per-adapter
 * `wrap...Error` helpers stay in their respective adapters because they
 * also construct the adapter-specific error variant (`GraphError`,
 * `TeamsError`, …) — only the string-level helpers belong here.
 *
 * SharePoint PDF download timeout fix introduced the
 * two-tier split. Audit follow-up extracted the helpers into this
 * module so TeamsClient (chatsvcagg) and any future client adapter can
 * reuse the same formatting without depending on `graph-client.ts`.
 */
import { NETWORK_RETRY_ADVICE } from '../domain/retry-advice.ts';

// JSON Graph / chatsvcagg calls return in seconds — 60s is the right budget
// to catch genuine hangs. Binary CDN body transfers and large chunked uploads
// scale with file size × network speed; 60s aborts mid-body for multi-MB
// files. The two-tier split gives the JSON tier fast-failure characteristics
// and the binary tier enough wall-clock to actually move bytes.
export const REQUEST_TIMEOUT_MS = 60_000;
export const BINARY_TRANSFER_TIMEOUT_MS = 5 * 60_000; // 5 min
export const REQUEST_TIMEOUT_LABEL = '60s';
export const BINARY_TRANSFER_TIMEOUT_LABEL = '5min';

// bare `fetch failed` / `request timed out after 60s` had
// zero context about which URL or method failed — an LLM caller cannot
// decide whether to retry without that. Prepend the request label
// (`GET /me/messages`) so the error envelope always names the call site.
// Transient transport flakiness (single `fetch failed` on parallel
// invocations that succeed sequentially) is also called out so the LLM
// knows to retry.
export const networkErrorMessage = (e: unknown, label: string, timeoutLabel: string): string => {
  const base = (() => {
    if (e instanceof Error && e.name === 'TimeoutError') return `request timed out after ${timeoutLabel}`;
    if (e instanceof Error && e.name === 'AbortError') return 'request aborted';
    if (e instanceof Error) return e.message;
    if (typeof e === 'string') return e;
    return 'network request failed';
  })();
  return `${base} (${label})${NETWORK_RETRY_ADVICE}`;
};

// A download URL holds a temporary access value in its query (`tempauth`), and
// a next-page link holds a cursor and the search words of the user. The text of
// an error and a log line name the request by its host and its path only (QA
// report N-1): this cuts the query from a URL, from a Graph path, and from a
// text that is not a URL.
export const requestTarget = (address: string): string => address.replace(/\?.*/s, '');

export type HttpMethod = 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';
export type TimeoutTier = 'json' | 'binary';

// A 92 MB deck through the CDN took longer than five minutes on a slow link
// (daily-brief register, 2026-09-16). The binary tier can be widened per
// machine with `ASKMARCEL_BINARY_TIMEOUT_MS`; anything that is not a positive
// number keeps the default, and the label follows the value in use.
const binaryTimeoutOverrideMs = (): number | undefined => {
  const raw = Number(process.env['ASKMARCEL_BINARY_TIMEOUT_MS']);
  return Number.isFinite(raw) && raw > 0 ? raw : undefined;
};

export const timeoutLabelFor = (tier: TimeoutTier): string => {
  if (tier !== 'binary') return REQUEST_TIMEOUT_LABEL;
  const override = binaryTimeoutOverrideMs();
  return override === undefined ? BINARY_TRANSFER_TIMEOUT_LABEL : `${Math.round(override / 1000)}s`;
};
export const timeoutMsFor = (tier: TimeoutTier): number => (tier === 'binary' ? (binaryTimeoutOverrideMs() ?? BINARY_TRANSFER_TIMEOUT_MS) : REQUEST_TIMEOUT_MS);

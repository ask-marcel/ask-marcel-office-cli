import { homedir } from 'node:os';
import { join } from 'node:path';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessToken, accessTokenUnsafe, SUBSTRATE_AUDIENCE } from '@ask-marcel/office-core/domain/access-token.ts';
import { decodeJwtPayload, isTokenFresh } from '@ask-marcel/office-core/domain/jwt-utils.ts';
import type { FileSystem } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { Logger } from '@ask-marcel/office-core/use-cases/ports/logger.ts';
import { createBunFileSystem } from '@ask-marcel/office-core/infra/filesystem-bun.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import { resolveAuthPaths } from '@ask-marcel/office-core/infra/auth-paths.ts';
import { missingBrowser } from './browser-capture-texts.ts';
import { playwrightLoader } from './playwright-loader.ts';

type BrowserTokenResult = { accessToken: AccessToken; refreshToken: string | null };

/**
 * Discriminated outcome of an elevated-token capture attempt. Distinct
 * failure variants let the caller pick the right error message. None of them
 * proves that the sign-in of the profile ended, so no caller wipes the profile
 * or clears its cookies because of one.
 *
 * was previously `AccessToken | null`, which conflated
 * "browser launch hung", "navigation broke", and "silent-SSO polling
 * timed out" into a single null and made the error message inaccurate.
 */
type ElevatedFailureReason = 'launch_timeout' | 'navigation_failed' | 'sso_timeout';
type ElevatedTokenResult = { readonly ok: true; readonly token: AccessToken } | { readonly ok: false; readonly reason: ElevatedFailureReason };

/**
 * chatsvcagg capture result. Carries the same three failure modes as
 * `ElevatedTokenResult` PLUS the parsed regional segment from the URL
 * the bearer rode on (`emea` / `amer` / `apac` / etc.) — the new
 * substrate host (`teams.microsoft.com/api/csa/<region>/api/...`) routes
 * per region, so callers must persist this alongside the token to
 * construct future URLs. See `gotcha_chatsvcagg_substrate_moved` in
 * the project memory for the 2026-05 migration that made this
 * necessary.
 */
type ChatsvcaggTokenResult = { readonly ok: true; readonly token: AccessToken; readonly region: string } | { readonly ok: false; readonly reason: ElevatedFailureReason };

/**
 * IC3 capture result. The "next-gen" Teams chat-message substrate at
 * `teams.microsoft.com/api/chatsvc/<region>/v1/users/ME/conversations/{id}/messages`
 * — the path Teams web actually uses for chat scrollback (the existing
 * chatsvcagg substrate at `/api/csa/<region>/api/v1/chats/{id}/messages`
 * is the chat-list aggregator and caps at the 200 most recent messages
 * with no working pagination cursor). The IC3 path supports `syncState`
 * + `startTime` pagination, unlocking arbitrary-depth chat history.
 *
 * Bearer audience: `https://ic3.teams.office.com`. Standard `Bearer`
 * authorization (NOT the purple-teams-documented `skype_token X`
 * header — those forks predate Teams' move to OAuth bearer on this
 * surface). Empirically discovered 2026-05-21 by widening the
 * Playwright capture listener.
 */
type Ic3TokenResult = { readonly ok: true; readonly token: AccessToken; readonly region: string } | { readonly ok: false; readonly reason: ElevatedFailureReason };

/**
 * Combined outcome of capturing all four tokens (Teams basic / M365
 * elevated / chatsvcagg substrate / IC3 substrate) inside one browser
 * session. introduced this for the basic+elevated
 * pair; chatsvcagg was added next; IC3 is the most recent leg, capturing
 * the bearer Teams web uses for unbounded chat-history reads.
 *
 * All four legs ride on the SAME `teams.microsoft.com` session, so
 * adding capture legs is essentially free — MSAL multiplexes the
 * audience-scoped bearers via silent acquisition.
 */
type BothTokensResult = {
  readonly teams: BrowserTokenResult | null;
  readonly elevated: ElevatedTokenResult;
  readonly chatsvcagg: ChatsvcaggTokenResult;
  readonly ic3: Ic3TokenResult;
  /**
   * Set when the Teams poll short-circuited because `freshCachedToken`
   * found a token written by a concurrent process. The caller
   * must NOT persist this result — the cache is already the source of
   * truth, and `refreshToken` is null here (persisting would clobber the
   * winner's rotated refresh token).
   */
  readonly fromCache?: true;
  /** A silent sign-in stopped on a page that waits for a person: a password, a second factor. */
  readonly needsPerson?: true;
  /** That page is not of Microsoft: mostly the sign-in of the organization, but it can be another page. */
  readonly doubtfulPage?: true;
};

/**
 * How a full sign-in capture runs. `skipCacheProbe`: a fresh token that another
 * process saved does not end the capture. `keepCookies`: when the profile is
 * already signed in, only the page storage is cleared, so the token grant fires
 * again with a silent sign-in. Without it the cookies are cleared too, which
 * deletes the 90-day "Stay signed in" cookie (`login --force` only). `silent`:
 * a program renews the session and nobody is there to type, so the capture has
 * a short limit, and a page that does not load ends it at once.
 */
type SignInCaptureOptions = { readonly skipCacheProbe?: boolean; readonly keepCookies?: boolean; readonly silent?: boolean };

type BrowserAuth = {
  /**
   * Capture an "elevated" Graph access token by navigating to a
   * different Microsoft web app whose first-party app identity is on
   * Microsoft's allow-list for ODSP `logicalPermissions` (the scope our
   * Teams web client token lacks for historical-version stream
   * content). Launches a HEADED browser (`launchContext(false)`) and
   * relies, best-effort, on the persistent profile's cookies to complete
   * sign-in silently. This is NOT guaranteed: when the SSO cookies lapse
   * the navigation lands on a sign-in wall and the capture times out, so the
   * caller treats a miss as non-fatal and points the user at an interactive
   * `login`. A headless window gets no token (2026-05-06). The 2026-07-19
   * probe that saw no persistent cookie ran on a profile that our own
   * `login --force` had wiped (corrected 2026-08-31, see auth/TOKEN-TIERS.md).
   *
   * Returns a discriminated union so the caller can distinguish the three
   * failure modes (browser-launch hang, navigation failure, silent-SSO
   * polling timeout). The caller decides whether the failure is fatal
   * (it isn't for most commands; only the version + chat commands need
   * this).
   *
   * Standalone fallback path: used by `getElevatedAccessToken` when the
   * cached elevated token expires and the Teams session is already in
   * the cache (no fresh sign-in needed). On `login`, use
   * `acquireBothTokens` instead so the user sees only one browser.
   *
   * `awaitSignIn` says a human asked for this and is watching, so the capture
   * gets the interactive `pollDeadlineMs` rather than the short silent cap:
   * long enough for a slow redirect chain, and long enough to fill in a
   * sign-in form if one appears. Without it the short cap applies and the
   * capture fails fast, which is what a background command needs.
   */
  acquireElevatedToken: (options?: { readonly awaitSignIn?: boolean }) => Promise<ElevatedTokenResult>;
  /**
   * Capture a chatsvcagg-audience bearer (Teams basic identity, but the
   * `chatsvcagg.teams.microsoft.com` resource instead of Graph) by
   * navigating headless to `teams.microsoft.com/v2/`. The persistent
   * profile's SSO cookies do the auth silently. Used by
   * `getChatsvcaggAccessToken()` when the cached chatsvcagg token has
   * expired and the basic Teams session is still warm.
   *
   * Same failure-mode shape as `acquireElevatedToken` — launch hang,
   * navigation failure, silent SSO timeout — so the auth-manager can
   * reuse the same auto-heal logic.
   */
  acquireChatsvcaggToken: () => Promise<ChatsvcaggTokenResult>;
  /**
   * Capture an IC3-audience bearer (aud `https://ic3.teams.office.com`,
   * same basic Teams appid). The bearer Teams web client uses to call
   * `teams.microsoft.com/api/chatsvc/<region>/v1/users/ME/conversations/{id}/messages`
   * — the chat-message substrate with proper `syncState` pagination,
   * enabling reads beyond the 200-message chatsvcagg cap. Same failure
   * modes as `acquireChatsvcaggToken`.
   */
  acquireIc3Token: () => Promise<Ic3TokenResult>;
  /**
   * capture BOTH tokens inside ONE browser session.
   * After the Teams response listener intercepts the Teams token,
   * navigate the SAME page to the elevated URL and harvest the
   * M365ChatClient bearer from outgoing request headers. Cookies are
   * live in memory, so federated SSO chains (e.g. third-party-IdP-fronted
   * tenants) work without a second visible sign-in.
   *
   * Returns `teams: null` if no Teams token came back within the full
   * `pollDeadlineMs` (5 min). Returns
   * `elevated: { ok: false, reason: ... }` if the elevated capture
   * failed inside the same session — caller decides whether to surface
   * the partial success.
   */
  acquireBothTokens: (teamsUrl: string, options?: SignInCaptureOptions) => Promise<BothTokensResult>;
  close: () => Promise<void>;
};

type ResponseLike = {
  url(): string;
  headers(): Record<string, string>;
  text(): Promise<string>;
};

type ResponseHandler = (response: ResponseLike) => void;

type PageLike = {
  on(event: 'response', handler: ResponseHandler): void;
  on(event: 'request', handler: RequestHandler): void;
  goto(url: string, options: { waitUntil: 'domcontentloaded'; timeout: number }): Promise<unknown>;
  url(): string;
  evaluate(fn: () => void): Promise<unknown>;
  close(): Promise<void>;
};

type ContextLike = {
  newPage(): Promise<PageLike>;
  clearCookies(): Promise<void>;
  close(): Promise<void>;
};

type LaunchOptions = {
  headless: boolean;
  channel?: 'msedge' | 'chrome';
  args: string[];
  // Playwright stops the browser when it did not start in this time. Its own
  // default is 180 s, and zero means no limit.
  timeout?: number;
};

type RequestLike = {
  url(): string;
  headers(): Record<string, string>;
};

type RequestHandler = (request: RequestLike) => void;

type BrowserAuthApi = {
  launchPersistentContext(profileDir: string, options: LaunchOptions): Promise<ContextLike>;
};

type ChromiumLike = {
  launchPersistentContext(profileDir: string, options: LaunchOptions): Promise<ContextLike>;
};

type PlaywrightLoader = () => Promise<{ readonly chromium: ChromiumLike }>;

type TraceFn = (message: string) => void;

type BrowserAuthConfig = {
  readonly logger: Logger;
  readonly fs: FileSystem;
  readonly trace?: TraceFn;
  /**
   * (login hang): probe for a fresh token that landed in the cache
   * WHILE the browser capture is polling. AAD SPA refresh tokens rotate, so
   * when two processes race, the loser's refresh fails and it falls into the
   * full multi-minute browser dance — while the winner's fresh token sits in
   * the cache the whole time. The Teams poll loop calls this every interval
   * and short-circuits (closing the browser) the moment it returns a token.
   */
  readonly freshCachedToken?: () => Promise<string | null>;
  /**
   * User-visible progress sink (stderr in production). The browser capture
   * can legitimately take minutes (federated SSO, interactive sign-in); these
   * one-liners are what separates "waiting on the user" from "hung".
   */
  readonly onProgress?: (line: string) => void;
  readonly profileDir?: string;
  readonly initialSettleMs?: number;
  readonly postReloginSettleMs?: number;
  readonly pollIntervalMs?: number;
  /**
   * How long to keep listening for the PREFERRED elevated identity after an
   * acceptable-but-weaker one has already been captured. See
   * `PREFERRED_ELEVATED_APP_ID`.
   */
  readonly elevatedPreferenceGraceMs?: number;
  readonly pollDeadlineMs?: number;
  /** The limit of a silent sign-in for the Teams token. Defaults to 90 s: a whole silent sign-in takes 37 to 64 s. */
  readonly silentPollDeadlineMs?: number;
  /**
   * The limit of a whole silent sign-in, from the start of the browser. A page
   * that never answers a script has no limit of its own. With the close, it stays under the 7 minutes after which another process
   * takes the lock (`token-cache-lock.ts`), so two browsers never share the
   * profile. Defaults to 4 minutes.
   */
  readonly silentLimitMs?: number;
  /** How long the close of the browser gets after that limit. Playwright kills a browser that does not close in 30 s. */
  readonly silentCloseLimitMs?: number;
  readonly navigationTimeoutMs?: number;
  /**
   * Deadline for the SILENT elevated-token recapture flow (no user
   * interaction expected — persistent profile cookies do the SSO).
   * Defaults to 20s. The audit () flagged that reusing the
   * 5-minute interactive `pollDeadlineMs` for this silent path made
   * `list-chats` etc. hang for minutes when cookies were stale, blowing
   * the LLM tool-call window. With a tight cap, the flow either yields
   * a token quickly or fails with `auth_failed: elevated token capture
   * timed out — run `ask-marcel-office login` to refresh.`
   *
   * The cap applies only when nobody is waiting. A caller passing
   * `awaitSignIn` (today just `login`) gets `pollDeadlineMs` instead, because
   * a silent capture that merely runs SLOW would otherwise fail here and send
   * `login` into the forced dance, whose cookie wipe costs the 90-day sign-in
   * session and guarantees the next run prompts.
   */
  readonly elevatedRecaptureTimeoutMs?: number;
  /**
   * Hard deadline on `launchPersistentContext`, for all the browsers it
   * tries, and then on `newPage`. Defaults to 60 s. Distinct from
   * `elevatedRecaptureTimeoutMs` so the error message can name which
   * step hung — launch vs polling. Audit previously
   * unguarded, so a hung Playwright launch (corrupt persistent profile
   * with stale `Singleton*` locks, or a slow browser binary) would
   * block the whole command indefinitely.
   */
  readonly elevatedLaunchTimeoutMs?: number;
};

const TOKEN_HOSTS = ['login.microsoftonline.com', 'login.live.com', 'login.microsoft.com'];

/**
 * App identities first-party Microsoft web apps use against Graph that
 * (verified 2026-05) are enrolled in ODSP `logicalPermissions` for
 * historical-version stream content — i.e., Bearer tokens issued under
 * these appids fetch /drives/{}/items/{}/versions/{ver}/content
 * successfully where the Teams web client (5e3ce6c0-...) hits a 403.
 *
 * Listed in priority order — the first match found while waiting for
 * the elevated capture wins.
 */
const ELEVATED_APP_IDS: ReadonlyArray<string> = [
  'c0ab8ce9-e9a0-42e7-b064-33d422df41f1', // M365ChatClient
  '4765445b-32c6-49b0-83e6-1d93765276ca', // OfficeHome (Graph audience also has the right scopes)
];

/**
 * Both entries of `ELEVATED_APP_IDS` emit a Graph-audience bearer on the SAME
 * m365.cloud.microsoft page load, 0.1-0.6s apart, in a random order — two live
 * probes on 2026-08-30 came back reversed. They are not interchangeable:
 * M365ChatClient carries `Chat.ReadBasic`, `Sites.ReadWrite.All` and
 * `Group.Read.All`; OfficeHome carries none of them and adds `Contacts.Read`
 * instead. Taking whichever bearer arrived first therefore made the elevated
 * tier's scope set a coin flip, and `list-chats` / `get-chat` failed with a
 * scope 403 on roughly half of all captures.
 *
 * So the capture HOLDS a weaker match and keeps listening for this one, giving
 * up the wait after `elevatedPreferenceGraceMs`. OfficeHome remains a genuine
 * fallback: a tenant where M365ChatClient never emits still gets a token, which
 * is what it got before.
 */
const PREFERRED_ELEVATED_APP_ID = 'c0ab8ce9-e9a0-42e7-b064-33d422df41f1';

type ElevatedPicker = {
  readonly offer: (appid: string, token: AccessToken) => void;
  /** The token to accept NOW: the preferred one, or a weaker one whose grace has run out. */
  readonly settled: () => AccessToken | null;
  /** The best token held, whether or not its grace has elapsed. For deadline expiry. */
  readonly held: () => AccessToken | null;
};

const createElevatedPicker = (graceMs: number): ElevatedPicker => {
  let preferred: AccessToken | null = null;
  let fallback: AccessToken | null = null;
  let fallbackAt = 0;
  return {
    offer: (appid, token) => {
      if (appid === PREFERRED_ELEVATED_APP_ID) {
        preferred ??= token;
        return;
      }
      if (fallback === null) {
        fallback = token;
        fallbackAt = Date.now();
      }
    },
    settled: () => preferred ?? (fallback !== null && Date.now() - fallbackAt >= graceMs ? fallback : null),
    held: () => preferred ?? fallback,
  };
};

const M365_CLOUD_URL = 'https://m365.cloud.microsoft/search';

// What a capture that keeps the cookies says when it clears the page storage.
const KEEP_COOKIES_PROGRESS =
  'Clearing the stored Teams page data so the sign-in can be captured again. The browser cookies stay, so the sign-in is usually silent and asks for no password.';

/**
 * The Microsoft Teams web client identity. The Phase A probe at
 * `scripts/probe-elevated-scopes.ts` confirmed empirically that the same
 * appid that mints the basic Graph token ALSO mints separate-audience
 * tokens for chatsvcagg, IC3, the Skype substrate, and Outlook — the
 * Teams web app multiplexes them via MSAL's `acquireTokenSilent` with
 * different `scopes` arrays. We piggy-back on the chatsvcagg one.
 */
const BASIC_TEAMS_APP_ID = '5e3ce6c0-2b1f-4285-8d4b-75ee78787346';

/**
 * Substrate audience the chatsvcagg capture is gated by. Adding to this
 * list would extend the capture to additional audiences from the same
 * identity (IC3 messaging, Skype, Outlook). Only chatsvcagg is needed for
 * Phase C; the others are Phase D candidates.
 */
const CHATSVCAGG_AUD = SUBSTRATE_AUDIENCE.chatsvcagg;

/**
 * Bearer audience Teams web uses for the IC3 (next-gen messaging)
 * substrate at `teams.microsoft.com/api/chatsvc/<region>/v1/...`. The
 * appid is the same basic Teams web client identity as the chatsvcagg
 * bearer; only the audience differs. Empirically confirmed 2026-05-21
 * via Playwright bearer-trace.
 */
const IC3_AUD = SUBSTRATE_AUDIENCE.ic3;

/**
 * Fallback region used when no `/api/csa/<region>/` URL was observed
 * during a chatsvcagg capture (e.g. the bearer rode on a request to a
 * different host or a path that pre-dates the 2026-05 substrate move).
 * `emea` is the only region we've empirically tested against — picking
 * it as the default means a partial capture (token but no region URL)
 * still produces a usable auth state for European tenants; AMER/APAC
 * tenants on the partial path will get a clear `HTTP 404 …` error from
 * the use-case rather than a silent miscall, which is acceptable given
 * how rare the partial-capture case is.
 */
const DEFAULT_CHATSVCAGG_REGION = 'emea';

/**
 * Pulls the regional segment from URLs of the shape
 * `https://teams.microsoft.com/api/csa/<region>/api/...`. Returns null
 * if the URL doesn't match (e.g. token bearer rode on a host outside
 * the substrate, which happens during early sign-in handshakes).
 */
const parseChatsvcaggRegion = (url: string): string | null => {
  // Matches both substrate path prefixes — chatsvcagg uses `/api/csa/<region>/`
  // and IC3 uses `/api/chatsvc/<region>/` — on either Teams host. Both emit the
  // same regional segment per tenant, so a single match unlocks region
  // resolution for both.
  //
  // `teams.cloud.microsoft` is where Microsoft moved the web app, and
  // `teams.microsoft.com` now redirects there; probed live 2026-08-31, after
  // that redirect EVERY substrate call goes to the new host. Anchored to the
  // old host alone this returned null, and a null region is expensive twice
  // over: the capture waits out its full deadline hoping for one, then ships
  // the `emea` fallback, so an APAC or AMER tenant queries the wrong region
  // with every command still reporting success. The host list stays explicit
  // rather than becoming a wildcard: the region steers real request URLs, so a
  // lookalike host must not be able to set it.
  const match = /^https:\/\/(?:teams\.microsoft\.com|teams\.cloud\.microsoft)\/api\/(?:csa|chatsvc)\/([a-z0-9-]+)\//i.exec(url);
  return match ? match[1].toLowerCase() : null;
};

/**
 * Standalone re-capture target for the chatsvcagg token — the Teams web
 * client at /v2/ emits the chatsvcagg bearer on its initial chat-list
 * load, which fires automatically on page settle when the persistent
 * profile's cookies are warm. Used by `acquireChatsvcaggToken()` when
 * the cached token has expired but the basic Teams session is still
 * valid.
 */
const TEAMS_WEB_URL = 'https://teams.cloud.microsoft/v2/';

// The host of a web page. Undefined for an error page of the browser.
const httpsHostOf = (url: string): string | undefined => /^https:\/\/([^/?#]+)/i.exec(url)?.[1]?.toLowerCase();
const TEAMS_HOSTS: ReadonlyArray<string | undefined> = ['teams.cloud.microsoft', 'teams.microsoft.com'];
const isMicrosoftSignIn = (url: string): boolean => TOKEN_HOSTS.includes(httpsHostOf(url) ?? '');

/**
 * A page where Microsoft or the organization waits for a person, at the limit of
 * a silent sign-in. Asked only at the limit, because a silent sign-in goes
 * through the same hosts (see `finishElevatedCapture`). The page of an
 * organization comes after an answer of the Microsoft sign-in. The page of a
 * hotel network comes in its place, and it says nothing about the sign-in.
 */
type PersonPage = 'microsoft' | 'other';
const personPageOf = (pageUrl: string, microsoftAnswered: boolean): PersonPage | undefined => {
  if (isMicrosoftSignIn(pageUrl)) return 'microsoft';
  const host = httpsHostOf(pageUrl);
  if (host === undefined || TEAMS_HOSTS.includes(host)) return undefined;
  return microsoftAnswered ? 'other' : undefined;
};

const SILENT_PROGRESS = 'Ask Marcel renews your Microsoft sign-in. A browser window opens and closes by itself: do not type in it.';

const PROXY_ENV_KEYS = ['HTTP_PROXY', 'HTTPS_PROXY', 'http_proxy', 'https_proxy'];

/**
 * Playwright drives the browser it launches over a LOCAL control connection, and
 * a proxy that captures localhost leaves the browser running but undriveable:
 * it opens, shows about:blank, and every attempt to drive it hangs until the
 * launch deadline reports what looks like a browser that never started.
 * Stripping the proxy from the environment keeps that connection direct.
 *
 * Recorded because it was nearly removed on 2026-09-07, on a theory that it
 * stranded the browser on a proxy-mandatory network. The actual cause of that
 * report was an EDR agent blocking the CDP pipe, which no proxy setting
 * affects. If a proxy-mandatory network ever does surface, the fix is a
 * localhost bypass rather than deleting this.
 */
const stripProxyEnv = (): void => {
  for (const k of PROXY_ENV_KEYS) delete process.env[k];
};

const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

const NOT_ENDED = Symbol('not ended');
// The result of the work, or NOT_ENDED when it takes longer than `ms`. The work goes on.
const endedWithin = async <T>(work: Promise<T>, ms: number): Promise<T | typeof NOT_ENDED> => {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const limit = new Promise<typeof NOT_ENDED>((resolve) => {
    timer = setTimeout(() => resolve(NOT_ENDED), ms);
  });
  try {
    return await Promise.race([work, limit]);
  } finally {
    clearTimeout(timer);
  }
};

/**
 * Best-effort dual-close: close the page then the context, swallowing
 * either failure. Used at the end of the chatsvcagg paths (token capture
 * + URL tracing) which share the same launch shape — Sonar's
 * `no-identical-functions` flagged the two prior inline copies as
 * duplicates, so this is the canonical version.
 */
const closeBrowserSession = async (page: PageLike, context: ContextLike): Promise<void> => {
  try {
    await page.close();
  } catch {
    // ignore
  }
  try {
    await context.close();
  } catch {
    // ignore
  }
};

const defaultProfileDir = (): string => resolveAuthPaths(homedir(), process.env).browserProfile;

const cleanupSingletonLocks = async (dir: string, fs: FileSystem): Promise<void> => {
  for (const name of ['SingletonLock', 'SingletonCookie', 'SingletonSocket']) {
    await fs.deleteIfExists(join(dir, name));
  }
};

const createPlaywrightApi = (loader: PlaywrightLoader): BrowserAuthApi => ({
  launchPersistentContext: async (profileDir, options) => {
    stripProxyEnv();
    const { chromium } = await loader();
    return chromium.launchPersistentContext(profileDir, options);
  },
});

// Settable from the environment so a slow launch can be told from a blocked
// one without shipping a build. The limit was 15 s, measured against a warm
// macOS launch, and a server with little free memory needed more (2026-12-14).
// One long limit and no retry: a retry stops a browser that is almost ready.
const launchTimeoutMs = (): number => {
  const fromEnv = Number(process.env['ASKMARCEL_LAUNCH_TIMEOUT_MS']);
  return Number.isFinite(fromEnv) && fromEnv > 0 ? fromEnv : 60_000;
};

// Edge or Chrome is not on this computer, or does not exist for this system.
const CHANNEL_NOT_INSTALLED = /Chromium distribution .* is not (?:found|supported)/;

// Playwright stopped the browser at the limit it was given. That limit is all
// the time the launch had left, so no other browser is tried after it.
const stoppedByPlaywright = (e: unknown): boolean => e instanceof Error && e.name === 'TimeoutError';

type Timings = {
  readonly initialSettleMs: number;
  readonly postReloginSettleMs: number;
  readonly pollIntervalMs: number;
  readonly pollDeadlineMs: number;
  readonly silentPollDeadlineMs: number;
  readonly silentLimitMs: number;
  readonly silentCloseLimitMs: number;
  readonly navigationTimeoutMs: number;
  readonly elevatedRecaptureTimeoutMs: number;
  readonly elevatedPreferenceGraceMs: number;
  readonly elevatedLaunchTimeoutMs: number;
};

const silentTimings = (config: Partial<BrowserAuthConfig>): Pick<Timings, 'silentPollDeadlineMs' | 'silentLimitMs' | 'silentCloseLimitMs'> => ({
  silentPollDeadlineMs: config.silentPollDeadlineMs ?? 90_000,
  silentLimitMs: config.silentLimitMs ?? 4 * 60 * 1000,
  silentCloseLimitMs: config.silentCloseLimitMs ?? 35_000,
});

// The waits of the browser flows: the config's, or the defaults.
const resolveTimings = (config: BrowserAuthConfig): Timings => ({
  initialSettleMs: config.initialSettleMs ?? 5000,
  postReloginSettleMs: config.postReloginSettleMs ?? 3000,
  pollIntervalMs: config.pollIntervalMs ?? 2000,
  pollDeadlineMs: config.pollDeadlineMs ?? 5 * 60 * 1000,
  ...silentTimings(config),
  navigationTimeoutMs: config.navigationTimeoutMs ?? 30_000,
  elevatedRecaptureTimeoutMs: config.elevatedRecaptureTimeoutMs ?? 20_000,
  elevatedPreferenceGraceMs: config.elevatedPreferenceGraceMs ?? 3000,
  elevatedLaunchTimeoutMs: config.elevatedLaunchTimeoutMs ?? launchTimeoutMs(),
});

// The bearer token of an outgoing request, with the two claims every listener
// sorts on. Undefined when the request carries no bearer, or a token without them.
type Bearer = { readonly raw: string; readonly appid: string; readonly aud: string };
const bearerOf = (req: RequestLike): Bearer | undefined => {
  const auth = req.headers()['authorization'];
  if (typeof auth !== 'string' || !auth.startsWith('Bearer ')) return undefined;
  const raw = auth.slice('Bearer '.length);
  const claims = decodeJwtPayload(raw);
  const appid = typeof claims['appid'] === 'string' ? claims['appid'] : undefined;
  const aud = typeof claims['aud'] === 'string' ? claims['aud'] : undefined;
  if (!appid || !aud) return undefined;
  return { raw, appid, aud };
};

const createBrowserAuthFromApi = (api: BrowserAuthApi, config: BrowserAuthConfig): BrowserAuth => {
  const { logger, fs } = config;
  // Default to no-op so the CLI is silent on success. Pass an explicit
  // trace (e.g., `(m) => process.stderr.write(m)`) for verbose debugging.
  const trace: TraceFn = config.trace ?? (() => {});
  const profileDir = config.profileDir ?? defaultProfileDir();
  const {
    initialSettleMs,
    postReloginSettleMs,
    pollIntervalMs,
    pollDeadlineMs,
    silentPollDeadlineMs,
    silentLimitMs,
    silentCloseLimitMs,
    navigationTimeoutMs,
    elevatedRecaptureTimeoutMs,
    elevatedPreferenceGraceMs,
    elevatedLaunchTimeoutMs,
  } = resolveTimings(config);
  const freshCachedToken = config.freshCachedToken ?? (async () => null);
  const onProgress = config.onProgress ?? (() => {});

  let context: ContextLike | null = null;
  let page: PageLike | null = null;

  // The closes that still run. A silent sign-in ends only after them: the lock is
  // free then, and another process may start a browser on the same profile.
  let closing: Promise<unknown> = Promise.resolve();
  const noteClose = (close: Promise<unknown>): void => {
    closing = Promise.allSettled([closing, close]);
  };
  const closeBrowser = async (open: ContextLike): Promise<void> => {
    const close = open.close();
    noteClose(close);
    await Promise.allSettled([close]);
  };

  const cleanup = async (): Promise<void> => {
    if (page) {
      try {
        await page.close();
      } catch {
        // ignore
      }
      page = null;
    }
    if (context) {
      const open = context;
      context = null;
      await closeBrowser(open);
    }
  };

  // A bare `catch {}` here logged the channel and threw the reason away, so a
  // launch failure on a machine that plainly has Edge was undiagnosable from a
  // user's trace. The reason is the whole value of the log line.
  const reasonOf = (e: unknown): string => (e instanceof Error ? (e.message.split('\n')[0] ?? 'unknown') : String(e));

  const launchContext = async (headless: boolean, limitMs: number): Promise<ContextLike> => {
    const deadline = Date.now() + limitMs;
    const remainingMs = (): number => Math.max(1, deadline - Date.now());
    let failedHere: unknown;
    for (const channel of ['msedge', 'chrome'] as const) {
      try {
        const ctx = await api.launchPersistentContext(profileDir, {
          headless,
          channel,
          args: ['--disable-blink-features=AutomationControlled'],
          timeout: remainingMs(),
        });
        logger.info('browser_launched', { channel, headless });
        trace(`[DEBUG] browser launched with channel: ${channel} (headless=${headless})\n`);
        return ctx;
      } catch (e) {
        const reason = reasonOf(e);
        logger.info('browser_launch_failed', { channel, reason });
        trace(`[DEBUG] browser launch failed for channel: ${channel} — ${reason}\n`);
        if (stoppedByPlaywright(e)) throw e;
        if (!CHANNEL_NOT_INSTALLED.test(reason)) failedHere ??= e;
      }
    }
    // The bundled Chromium is the last rung, and the one most likely to be
    // waiting when a shared deadline expires. Name its failure too.
    try {
      const ctx = await api.launchPersistentContext(profileDir, {
        headless,
        args: ['--disable-blink-features=AutomationControlled'],
        timeout: remainingMs(),
      });
      logger.info('browser_launched', { channel: 'bundled', headless });
      trace(`[DEBUG] browser launched with channel: bundled (headless=${headless})\n`);
      return ctx;
    } catch (e) {
      const reason = reasonOf(e);
      logger.info('browser_launch_failed', { channel: 'bundled', reason });
      trace(`[DEBUG] browser launch failed for channel: bundled — ${reason}\n`);
      // An installed browser that fails is the problem, not the Chromium that nobody needs beside it.
      throw failedHere !== undefined && missingBrowser(String(e)) !== undefined ? failedHere : e;
    }
  };

  /**
   * Capture an elevated Graph token by navigating to m365.cloud.microsoft
   * (or another candidate Microsoft web app). The persistent profile's
   * SSO cookies do the auth silently — no UI prompt — provided the user
   * has previously completed the Teams login.
   *
   * Strategy: intercept outgoing `Authorization: Bearer ...` headers,
   * decode each JWT, return the first one whose `appid` is on the
   * ODSP-elevated allow-list.
   */
  /**
   * Race a promise against a hard-deadline reject. Used to wrap
   * Playwright's `launchPersistentContext` and `newPage` which can
   * hang indefinitely on profile corruption / filesystem locks.
   * The shared sentinel error is detected by its marker message so the
   * outer handler can attribute the failure to `launch_timeout`
   * specifically (rather than the generic catch-all). Using a plain
   * Error with a literal-string message rather than a Symbol because
   * `@typescript-eslint/prefer-promise-reject-errors` (strict-lint)
   * requires rejection reasons to be Errors, and atelier rule 10
   * forbids custom Error subclasses.
   */
  const ELEVATED_LAUNCH_TIMEOUT_MESSAGE = 'ask-marcel-office:elevated_launch_timeout';
  const isLaunchTimeout = (e: unknown): boolean => stoppedByPlaywright(e) || (e instanceof Error && e.message === ELEVATED_LAUNCH_TIMEOUT_MESSAGE);
  const withLaunchTimeout = async <T>(p: Promise<T>, ms: number): Promise<T> => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const timeout = new Promise<T>((_, reject) => {
      timer = setTimeout(() => reject(new Error(ELEVATED_LAUNCH_TIMEOUT_MESSAGE)), ms);
    });
    try {
      return await Promise.race([p, timeout]);
    } finally {
      if (timer !== undefined) clearTimeout(timer);
    }
  };

  // Playwright stops a browser at the launch limit, but the two clocks are not
  // the same: one that still opens after the capture gave up is closed, so it
  // does not keep the profile or the process. Its own failure changes nothing.
  const closeLateBrowser = (launch: Promise<ContextLike>): void => {
    noteClose(launch.then((late) => late.close()));
  };

  type Session = { readonly ctx: ContextLike; readonly page: PageLike };

  // Launch a browser and open a page, each under the launch deadline. Undefined
  // on a timeout, after `onTimeout` names the phase; any other failure throws.
  const openSession = async (headless: boolean, onTimeout: (phase: 'launch' | 'newPage') => void, limitMs = elevatedLaunchTimeoutMs): Promise<Session | undefined> => {
    let ctx: ContextLike;
    const launch = launchContext(headless, limitMs);
    try {
      ctx = await withLaunchTimeout(launch, limitMs);
    } catch (e) {
      if (!isLaunchTimeout(e)) throw e;
      closeLateBrowser(launch);
      onTimeout('launch');
      return undefined;
    }
    try {
      return { ctx, page: await withLaunchTimeout(ctx.newPage(), limitMs) };
    } catch (e) {
      await closeBrowser(ctx);
      if (!isLaunchTimeout(e)) throw e;
      onTimeout('newPage');
      return undefined;
    }
  };

  // Navigate without throwing: the capture may still succeed from what the page
  // loaded. False on a failure, which `label` traces.
  const navigateTo = async (target: PageLike, url: string, label: string): Promise<boolean> => {
    try {
      await target.goto(url, { waitUntil: 'domcontentloaded', timeout: navigationTimeoutMs });
      return true;
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      trace(`[DEBUG] ${label}: ${msg}\n`);
      return false;
    }
  };

  // Polls for the elevated token until its deadline, then closes the browser and reports.
  const finishElevatedCapture = async (picker: ElevatedPicker, session: Session, awaitSignIn: boolean, navigationFailed: boolean): Promise<ElevatedTokenResult> => {
    const { ctx: elevatedCtx, page: elevatedPage } = session;
    // Settle: silent SSO capture happens within 3-8s when cookies are warm.
    // The elevated path is non-interactive — the popup is opened with the
    // persistent profile and either silent SSO completes (token captured) or
    // the cookies are stale and silent SSO can't proceed without UI prompts
    // we don't drive. Use a SHORT deadline (default 20s) and fail fast with
    // a clear discriminated failure so the caller can decide whether to
    // retry or surface the error.
    // Two budgets, chosen by who is waiting. A background command keeps the
    // short cap and fails fast. A human who ran `login` gets the interactive
    // one, because on this tenant a SUCCESSFUL silent capture measured longer
    // than the 20s cap: it then failed, `login` escalated to the forced dance,
    // and that dance's cookie wipe destroyed the 90-day sign-in session, so the
    // next run had to prompt for real. Measured 2026-08-31, and it is the loop
    // behind "even nothing looks expired, I still get the login page".
    //
    // Deliberately NOT gated on the page sitting at an AAD sign-in URL: a
    // silent SSO redirects THROUGH those same hosts, so the URL says nothing
    // about whether a human is needed. Acting on it closed a capture that was
    // about to succeed.
    const shortDeadline = Date.now() + elevatedRecaptureTimeoutMs;
    const elevatedDeadline = awaitSignIn ? Date.now() + pollDeadlineMs : shortDeadline;
    let announced = false;
    while (Date.now() < elevatedDeadline) {
      const settled = picker.settled();
      if (settled) {
        trace('[DEBUG] elevated capture: token found, closing\n');
        await closeBrowserSession(elevatedPage, elevatedCtx);
        return { ok: true, token: settled };
      }
      // Silence until the silent route has plainly not worked; past that the
      // window is probably showing a sign-in form and the user needs telling.
      if (awaitSignIn && !announced && Date.now() >= shortDeadline) {
        announced = true;
        onProgress(
          `Elevated token is taking longer than usual — if a sign-in screen is showing, complete it in the browser window (waiting up to ${Math.round(pollDeadlineMs / 60000)} min)…`
        );
      }
      await sleep(pollIntervalMs);
    }

    // A weaker token that landed just before the deadline never got its grace
    // window; keep it rather than report a timeout on a capture that worked.
    const held = picker.held();
    if (held) {
      trace('[DEBUG] elevated capture: deadline reached holding a fallback, keeping it\n');
      await closeBrowserSession(elevatedPage, elevatedCtx);
      return { ok: true, token: held };
    }

    await closeBrowserSession(elevatedPage, elevatedCtx);
    if (navigationFailed) {
      trace('[DEBUG] elevated capture: deadline expired after navigation failure\n');
      logger.info('elevated_token_navigation_failed');
      return { ok: false, reason: 'navigation_failed' };
    }
    trace('[DEBUG] elevated capture: deadline expired, no elevated token captured\n');
    logger.info('elevated_token_capture_timeout');
    return { ok: false, reason: 'sso_timeout' };
  };

  const acquireElevatedToken = async (options?: { readonly awaitSignIn?: boolean }): Promise<ElevatedTokenResult> => {
    await cleanupSingletonLocks(profileDir, fs);

    const picker = createElevatedPicker(elevatedPreferenceGraceMs);

    // Headless flakiness with Microsoft anti-automation has been
    // observed on m365.cloud.microsoft — the SPA sometimes refuses to
    // run its OAuth dance in headless mode. Visible launch is the
    // safer default. The window opens and closes within seconds; user
    // sees a brief flash but no interaction is required.
    //
    // wrap launch + newPage in a hard timeout
    // so a hung Playwright doesn't block the whole command. Previously
    // unguarded — a corrupt profile with stale Singleton locks would
    // hang indefinitely.
    const session = await openSession(false, (phase) => {
      trace(`[DEBUG] elevated capture: ${phase === 'launch' ? 'launchContext' : 'newPage'} timed out after ${elevatedLaunchTimeoutMs}ms\n`);
      logger.info('elevated_token_launch_timeout', phase === 'launch' ? { ms: elevatedLaunchTimeoutMs } : { ms: elevatedLaunchTimeoutMs, phase });
    });
    if (!session) return { ok: false, reason: 'launch_timeout' };
    const elevatedPage = session.page;

    elevatedPage.on('request', (req) => {
      if (picker.settled()) return;
      const bearer = bearerOf(req);
      if (!bearer || !ELEVATED_APP_IDS.includes(bearer.appid)) return;
      if (bearer.aud !== 'https://graph.microsoft.com') return;
      const validated = accessToken(bearer.raw);
      if (!validated.ok) return;
      picker.offer(bearer.appid, validated.value);
      logger.info('elevated_token_captured', { appid: bearer.appid, len: validated.value.length });
      trace(`[DEBUG] elevated token captured  appid=${bearer.appid}  len=${validated.value.length}\n`);
    });

    logger.info('browser_navigating', { url: M365_CLOUD_URL, purpose: 'elevated' });
    trace(`[DEBUG] elevated capture: navigating to ${M365_CLOUD_URL}\n`);
    const navigationFailed = !(await navigateTo(elevatedPage, M365_CLOUD_URL, 'elevated nav error'));

    return finishElevatedCapture(picker, session, options?.awaitSignIn === true, navigationFailed);
  };

  // What the single session captured besides the Teams token.
  type Captures = { readonly elevated: AccessToken | null; readonly chatsvcagg: AccessToken | null; readonly ic3: AccessToken | null; readonly region: string | null };

  // The result of a session that captured the Teams token, and the logs of what it missed.
  const reportBoth = (teams: BrowserTokenResult, captures: Captures, navigationFailed: boolean): BothTokensResult => {
    const elevatedFailureReason: ElevatedFailureReason = navigationFailed ? 'navigation_failed' : 'sso_timeout';
    const elevatedResult: ElevatedTokenResult = captures.elevated ? { ok: true, token: captures.elevated } : { ok: false, reason: elevatedFailureReason };
    // Region defaults to `DEFAULT_CHATSVCAGG_REGION` ('emea') when we captured a
    // bearer but never saw a substrate URL — a partial capture. Better than
    // dropping the token: European tenants (the dominant case during 2026-05
    // probing) keep working; other-region tenants get a clear HTTP 404 from
    // the use-case rather than a silent failure. The region is logged at
    // `chatsvcagg_region_captured` when it's parsed; absence in the trace is
    // the signal that the fallback was used.
    const region = captures.region ?? DEFAULT_CHATSVCAGG_REGION;
    const chatsvcaggResult: ChatsvcaggTokenResult = captures.chatsvcagg ? { ok: true, token: captures.chatsvcagg, region } : { ok: false, reason: 'sso_timeout' };
    const ic3Result: Ic3TokenResult = captures.ic3 ? { ok: true, token: captures.ic3, region } : { ok: false, reason: 'sso_timeout' };
    if (!captures.elevated) {
      trace('[DEBUG] acquireBothTokens: elevated deadline expired, Teams kept\n');
      logger.info('elevated_token_capture_timeout');
    }
    if (!captures.chatsvcagg) {
      trace('[DEBUG] acquireBothTokens: chatsvcagg settle expired, Teams kept\n');
      logger.info('chatsvcagg_token_capture_timeout');
    }
    if (!captures.ic3) {
      trace('[DEBUG] acquireBothTokens: ic3 settle expired, Teams kept\n');
      logger.info('ic3_token_capture_timeout');
    }
    return { teams, elevated: elevatedResult, chatsvcagg: chatsvcaggResult, ic3: ic3Result };
  };

  // No Teams token came, so nothing was captured.
  const nothingCaptured = (reason: ElevatedFailureReason, personPage?: PersonPage): BothTokensResult => ({
    teams: null,
    elevated: { ok: false, reason },
    chatsvcagg: { ok: false, reason },
    ic3: { ok: false, reason },
    ...(personPage === undefined ? {} : { needsPerson: true }),
    ...(personPage === 'other' ? { doubtfulPage: true } : {}),
  });

  // Who watches the sign-in window, and thus how long it waits for the Teams token.
  type SignInWatch = { readonly silent: boolean; readonly limitMs: number };
  const signInWatch = (options: SignInCaptureOptions | undefined): SignInWatch => {
    const silent = options?.silent === true;
    return { silent, limitMs: silent ? silentPollDeadlineMs : pollDeadlineMs };
  };
  const personPageOn = (target: PageLike, watch: SignInWatch, microsoftAnswered: boolean): PersonPage | undefined =>
    watch.silent ? personPageOf(target.url(), microsoftAnswered) : undefined;

  // Opens the Teams page. False when a silent sign-in must stop there: with no
  // page (no network), its window would stay empty in front of the person. With
  // a person at the window, a failed navigation is not fatal.
  const openSignInPage = async (target: PageLike, url: string, watch: SignInWatch): Promise<boolean> => {
    if (watch.silent) onProgress(SILENT_PROGRESS);
    const loaded = await navigateTo(target, url, 'acquireBothTokens: navigation error (non-fatal)');
    if (loaded) logger.info('browser_navigated', { url });
    return loaded || !watch.silent;
  };

  // The limit of a silent sign-in ends a capture from outside. The capture says
  // what it holds so far, and stops at its next wait.
  type CaptureRun = { readonly launchLimitMs: number; readonly isStopped: () => boolean; readonly holds: (soFar: () => BothTokensResult) => void };
  const WITHOUT_LIMIT: CaptureRun = { launchLimitMs: elevatedLaunchTimeoutMs, isStopped: () => false, holds: () => undefined };

  /**
   * single-session capture of BOTH tokens.
   *
   * Opens ONE browser context, attaches both response (Teams token) and
   * request (elevated token) listeners up front, navigates the page
   * through the Teams sign-in, then — without closing — navigates the
   * same page to the elevated URL so the cookie chain that the user
   * just authenticated against is still live in memory. Closes the
   * browser exactly once at the end.
   *
   * Fixes the user-visible "loop of browser open/close" symptom on
   * federated tenants (ExampleCorp / a third-party IdP): the old two-session flow opened a
   * separate browser for the elevated step and silent SSO couldn't
   * re-establish the federated cookie chain quickly enough — the
   * second browser would flash through what looked like a fresh login
   * prompt. With this method, the elevated step runs on the same
   * already-authenticated page.
   */
  const captureAll = async (teamsUrl: string, options: SignInCaptureOptions | undefined, run: CaptureRun): Promise<BothTokensResult> => {
    const pause = async (ms: number): Promise<void> => {
      await sleep(ms);
      if (run.isStopped()) throw new Error('the silent sign-in reached its limit');
    };
    const elevatedUrl = M365_CLOUD_URL;
    trace('[DEBUG] acquireBothTokens: ENTER\n');
    await cleanupSingletonLocks(profileDir, fs);

    let capturedAccess: AccessToken | null = null;
    let capturedRefresh: string | null = null;
    const elevatedPicker = createElevatedPicker(elevatedPreferenceGraceMs);
    let capturedChatsvcagg: AccessToken | null = null;
    let capturedChatsvcaggRegion: string | null = null;
    let capturedIc3: AccessToken | null = null;

    const session = await openSession(
      false,
      (phase) => {
        trace(`[DEBUG] acquireBothTokens: ${phase === 'launch' ? 'launch' : 'newPage'} timed out after ${elevatedLaunchTimeoutMs}ms\n`);
      },
      run.launchLimitMs
    );
    if (!session) return nothingCaptured('launch_timeout');
    context = session.ctx;
    page = session.page;
    const activeCtx = session.ctx;
    const activePage = session.page;

    const watch = signInWatch(options);
    let microsoftAnswered = false;
    activePage.on('response', (r) => {
      microsoftAnswered ||= isMicrosoftSignIn(r.url());
    });

    // Teams response listener — captures the Graph token grant response.
    const handleTeamsResponse = async (r: ResponseLike): Promise<void> => {
      if (capturedAccess) return;
      const url = r.url();
      if (!TOKEN_HOSTS.some((d) => url.includes(d))) return;
      const ct = r.headers()['content-type'] ?? '';
      if (!ct.includes('json')) return;
      try {
        const body = await r.text();
        if (!body.includes('access_token')) return;
        const data = JSON.parse(body) as { access_token?: string; refresh_token?: string };
        const raw = data.access_token ?? '';
        const validated = accessToken(raw);
        if (!validated.ok) {
          trace(`[DEBUG] acquireBothTokens: non-graph token skipped, len: ${raw.length}\n`);
          return;
        }
        capturedAccess = validated.value;
        capturedRefresh = data.refresh_token ?? null;
        logger.info('token_captured', { len: validated.value.length });
        trace(`[DEBUG] acquireBothTokens: graph token captured, len: ${validated.value.length}\n`);
      } catch {
        // ignore parse errors
      }
    };
    activePage.on('response', (r) => {
      void handleTeamsResponse(r);
    });

    // Unified request listener — captures three things from outgoing
    // Authorization bearers (multiplexed by MSAL on a single
    // teams.microsoft.com session):
    // 1. Elevated Graph bearer (ODSP-allowlisted appid + Graph aud)
    // 2. chatsvcagg-audience bearer (basic Teams appid + chatsvcagg aud)
    // 3. The substrate region from `/api/csa/<region>/` URLs the
    // chatsvcagg bearer rides on (post-2026-05 substrate move:
    // `chatsvcagg.teams.microsoft.com` was retired in favour of
    // `teams.microsoft.com/api/csa/<region>/api/...` per-region
    // routing — see `gotcha_chatsvcagg_substrate_moved` in memory).
    // Also emits a `chatsvcagg_request` trace per unique URL the bearer
    // rides on so the next substrate migration is self-diagnosable.
    const seenChatsvcaggRoutes = new Set<string>();
    const takeRegion = (url: string, traceLabel: string): void => {
      const region = capturedChatsvcaggRegion ? null : parseChatsvcaggRegion(url);
      if (region === null) return;
      capturedChatsvcaggRegion = region;
      logger.info('chatsvcagg_region_captured', { region });
      trace(`[DEBUG] ${traceLabel}: ${region}\n`);
    };
    const offerElevated = ({ raw, appid, aud }: Bearer): void => {
      if (!ELEVATED_APP_IDS.includes(appid) || aud !== 'https://graph.microsoft.com') return;
      const validated = accessToken(raw);
      if (!validated.ok) return;
      elevatedPicker.offer(appid, validated.value);
      logger.info('elevated_token_captured', { appid, len: validated.value.length });
      trace(`[DEBUG] acquireBothTokens: elevated token captured appid=${appid}\n`);
    };
    const takeChatsvcagg = (req: RequestLike, raw: string): void => {
      // chatsvcagg tokens have aud=chatsvcagg, not Graph — can't go
      // through `accessToken()`'s Graph-audience validator. Validate
      // freshness directly and skip malformed payloads.
      if (!capturedChatsvcagg && raw.startsWith('eyJ') && isTokenFresh(raw)) {
        capturedChatsvcagg = accessTokenUnsafe(raw);
        logger.info('chatsvcagg_token_captured', { len: raw.length });
        trace(`[DEBUG] acquireBothTokens: chatsvcagg token captured len=${raw.length}\n`);
      }
      const url = req.url();
      if (!seenChatsvcaggRoutes.has(url)) {
        seenChatsvcaggRoutes.add(url);
        logger.info('chatsvcagg_request', { url });
        trace(`[DEBUG] chatsvcagg_request: ${url}\n`);
      }
      takeRegion(url, 'chatsvcagg region captured');
    };
    const takeIc3 = (req: RequestLike, raw: string): void => {
      // IC3 bearer — same identity as chatsvcagg, different audience.
      // Used by Teams web for `/api/chatsvc/<region>/v1/...` calls which
      // include the paginated chat-history endpoint. Same JWT-validator
      // skip rationale as chatsvcagg (aud is not Graph).
      if (raw.startsWith('eyJ') && isTokenFresh(raw)) {
        capturedIc3 = accessTokenUnsafe(raw);
        logger.info('ic3_token_captured', { len: raw.length });
        trace(`[DEBUG] acquireBothTokens: ic3 token captured len=${raw.length}\n`);
      }
      // Region also resolvable from `/api/chatsvc/<region>/` URLs the IC3
      // bearer rides on — feeds the same `capturedChatsvcaggRegion` slot
      // (regions match per tenant; the parser handles both prefixes).
      takeRegion(req.url(), 'region captured via ic3 url');
    };
    const companionsCaptured = (): boolean => Boolean(capturedChatsvcagg && capturedChatsvcaggRegion && capturedIc3);
    activePage.on('request', (req) => {
      if (elevatedPicker.settled() && companionsCaptured()) return;
      const bearer = bearerOf(req);
      if (!bearer) return;
      offerElevated(bearer);
      if (bearer.appid !== BASIC_TEAMS_APP_ID) return;
      if (bearer.aud === CHATSVCAGG_AUD) takeChatsvcagg(req, bearer.raw);
      if (bearer.aud === IC3_AUD && !capturedIc3) takeIc3(req, bearer.raw);
    });

    run.holds(() => {
      if (capturedAccess === null) return nothingCaptured('sso_timeout', personPageOn(activePage, watch, microsoftAnswered));
      const held: Captures = { elevated: elevatedPicker.held(), chatsvcagg: capturedChatsvcagg, ic3: capturedIc3, region: capturedChatsvcaggRegion };
      return reportBoth({ accessToken: capturedAccess, refreshToken: capturedRefresh }, held, false);
    });

    // Navigate to teamsUrl and wait for sign-in to complete.
    trace(`[DEBUG] acquireBothTokens: navigating to ${teamsUrl}\n`);
    logger.info('browser_navigating', { url: teamsUrl });
    if (!(await openSignInPage(activePage, teamsUrl, watch))) {
      await cleanup();
      return nothingCaptured('navigation_failed');
    }

    trace(`[DEBUG] acquireBothTokens: initial settle for ${initialSettleMs}ms\n`);
    await pause(initialSettleMs);

    // A capture that keeps the cookies clears only the page storage below: the
    // token grant fires again from a silent sign-in on the kept cookies.
    const clearCookiesUnlessKept = async (): Promise<void> => {
      if (options?.keepCookies === true) {
        onProgress(KEEP_COOKIES_PROGRESS);
        return;
      }
      onProgress(
        'Clearing the browser session so the sign-in can be re-captured — this deletes the 90-day "Stay signed in" cookie, so you may be asked for your password. A plain `ask-marcel-office-auth login` refreshes the elevated token without clearing it.'
      );
      await activeCtx.clearCookies();
    };

    // Force re-login if the persistent profile dropped us into an
    // already-signed-in session — the old token grant happened before
    // our listener was attached, so we need to redo the OAuth dance.
    const forceFreshLoginIfSignedIn = async (): Promise<void> => {
      const currentUrl = activePage.url();
      trace(`[DEBUG] acquireBothTokens: after settle, currentUrl = ${currentUrl}\n`);
      if (capturedAccess || currentUrl.includes('login.microsoftonline.com') || currentUrl.includes('login.live.com')) return;
      trace('[DEBUG] acquireBothTokens: already signed in — clearing session to force fresh login\n');
      logger.info('browser_force_relogin', { url: currentUrl });
      // Said out loud because it is expensive and invisible. The wipe is needed
      // (the BASIC token is read off the grant RESPONSE, so the grant has to
      // re-fire with the listener attached), but it also takes
      // ESTSAUTHPERSISTENT, the ~90-day "Stay signed in" cookie, so the NEXT
      // capture has no session to SSO with and serves a real sign-in page. A
      // user who reached for `--force` on every prompt was re-arming the prompt
      // each time (2026-08-31). Emitted here rather than in the CLI flag
      // description so MCP and library callers hear it too, and so it can only
      // fire when a session is actually being destroyed.
      await clearCookiesUnlessKept();
      try {
        await activePage.evaluate(() => {
          localStorage.clear();
          sessionStorage.clear();
        });
      } catch {
        // ignore
      }
      try {
        await activePage.goto(teamsUrl, { waitUntil: 'domcontentloaded', timeout: navigationTimeoutMs });
      } catch {
        // non-fatal
      }
      await pause(postReloginSettleMs);
    };
    await forceFreshLoginIfSignedIn();

    // Poll until Teams token captured OR poll-deadline expires (5 min) OR a
    // concurrent process lands a fresh token in the cache, which it returns.
    const pollForTeamsToken = async (): Promise<AccessToken | undefined> => {
      trace(`[DEBUG] acquireBothTokens: polling for Teams token, ${watch.limitMs / 1000}s deadline\n`);
      if (!watch.silent) onProgress(`Browser window open — if a sign-in screen appears, complete it there (waiting up to ${Math.round(watch.limitMs / 60000)} min)…`);
      const teamsDeadline = Date.now() + watch.limitMs;
      let pollCount = 0;
      while (Date.now() < teamsDeadline && !capturedAccess) {
        // `login --force` (skipCacheProbe) wants a full re-capture, so the
        // concurrent-refresh short-circuit must NOT fire — otherwise the still-valid
        // cached basic token closes the browser before the elevated/ic3 legs run.
        const concurrent = options?.skipCacheProbe === true ? null : await freshCachedToken();
        const validated = concurrent === null ? undefined : accessToken(concurrent);
        if (validated?.ok) return validated.value;
        pollCount += 1;
        if (pollCount % 10 === 0) {
          trace(`[DEBUG] acquireBothTokens: still polling for Teams token, url=${activePage.url()}\n`);
        }
        await pause(pollIntervalMs);
      }
      return undefined;
    };
    const fromCache = await pollForTeamsToken();
    if (fromCache !== undefined) {
      trace('[DEBUG] acquireBothTokens: fresh cache token appeared mid-poll — short-circuiting\n');
      logger.info('browser_poll_cache_short_circuit');
      onProgress('Token was refreshed by another process — closing the browser.');
      await cleanup();
      return {
        teams: { accessToken: fromCache, refreshToken: null },
        fromCache: true,
        elevated: { ok: false, reason: 'sso_timeout' },
        chatsvcagg: { ok: false, reason: 'sso_timeout' },
        ic3: { ok: false, reason: 'sso_timeout' },
      };
    }

    if (!capturedAccess) {
      trace('[DEBUG] acquireBothTokens: Teams token deadline expired\n');
      const personPage = personPageOn(activePage, watch, microsoftAnswered);
      await cleanup();
      return nothingCaptured('sso_timeout', personPage);
    }

    // Teams token captured. The chatsvcagg bearer fires from teams.microsoft.com
    // itself when the page makes its first chat-list call after sign-in — wait
    // a brief best-effort settle on the same page (uses the existing
    // postReloginSettleMs budget). If chatsvcagg hasn't fired yet, the silent
    // re-capture path picks it up on first command use. Also wait for the
    // substrate region: empirically the region URL fires a beat AFTER the
    // token mint, so a token-only exit would persist with the fallback
    // region — worse for AMER/APAC tenants.
    const chatsvcaggSettleDeadline = Date.now() + postReloginSettleMs;
    while (Date.now() < chatsvcaggSettleDeadline && !companionsCaptured()) {
      await pause(pollIntervalMs);
    }

    onProgress('Signed in — capturing companion tokens (Teams chat / elevated; up to ~30 s)…');
    trace(`[DEBUG] acquireBothTokens: Teams captured; navigating to elevated ${elevatedUrl}\n`);
    logger.info('browser_navigating', { url: elevatedUrl, purpose: 'elevated_same_session' });
    const navigationFailed = !(await navigateTo(activePage, elevatedUrl, 'acquireBothTokens: elevated navigation error'));

    const elevatedDeadline = Date.now() + elevatedRecaptureTimeoutMs;
    while (Date.now() < elevatedDeadline && !elevatedPicker.settled()) {
      await pause(pollIntervalMs);
    }
    // `held`, not `settled`: a fallback captured inside the grace window at the
    // deadline is still a working token.
    const capturedElevated = elevatedPicker.held();

    await cleanup();
    onProgress('Sign-in complete — browser closed.');

    const captures: Captures = { elevated: capturedElevated, chatsvcagg: capturedChatsvcagg, ic3: capturedIc3, region: capturedChatsvcaggRegion };
    return reportBoth({ accessToken: capturedAccess, refreshToken: capturedRefresh }, captures, navigationFailed);
  };

  // Closes the whole browser, not its page first: a page that hangs can keep its
  // own close waiting for ever. Then waits for each close that still runs, also one
  // that began before the limit, or that of a browser that started too late.
  const closeBeforeTheEnd = async (): Promise<void> => {
    const open = context;
    context = null;
    page = null;
    if (open !== null) noteClose(open.close());
    if ((await endedWithin(closing, silentCloseLimitMs)) === NOT_ENDED) logger.warn('silent_sign_in_browser_not_closed', { ms: silentCloseLimitMs });
  };

  // A silent sign-in has one limit around all its steps, and nobody is there to
  // close a window that hangs. A session that was captured before the limit counts.
  const captureWithinLimit = async (teamsUrl: string, options: SignInCaptureOptions): Promise<BothTokensResult> => {
    // For two steps: the browser, then its first page. Together they end before the
    // limit, also on a computer that is set to a longer start, so no browser opens after it.
    const launchLimitMs = Math.min(elevatedLaunchTimeoutMs, silentLimitMs * 0.45);
    let stopped = false;
    let soFar: (() => BothTokensResult) | undefined;
    const capture = captureAll(teamsUrl, options, { launchLimitMs, isStopped: () => stopped, holds: (held) => (soFar = held) });
    const done = await endedWithin(capture, silentLimitMs);
    if (done !== NOT_ENDED) {
      await closeBeforeTheEnd();
      return done;
    }
    stopped = true;
    capture.catch(() => undefined);
    logger.warn('silent_sign_in_stopped', { ms: silentLimitMs });
    // Undefined before the browser runs.
    const held = soFar?.() ?? nothingCaptured('launch_timeout');
    await closeBeforeTheEnd();
    return held;
  };

  const acquireBothTokens = (teamsUrl: string, options?: SignInCaptureOptions): Promise<BothTokensResult> =>
    options?.silent === true ? captureWithinLimit(teamsUrl, options) : captureAll(teamsUrl, options, WITHOUT_LIMIT);

  // Shared standalone-recapture path for chatsvcagg/IC3 — both ride on the
  // same `teams.microsoft.com/v2/` session and only differ in JWT audience.
  // `kind` parameterizes log/trace strings so a future capture-failure
  // diagnostic can tell the substrates apart without grep gymnastics.
  const acquireSubstrateToken = async (kind: 'chatsvcagg' | 'ic3', targetAud: string): Promise<ChatsvcaggTokenResult> => {
    trace(`[DEBUG] acquire${kind}Token: ENTER\n`);
    await cleanupSingletonLocks(profileDir, fs);

    let captured: AccessToken | null = null;
    let capturedRegion: string | null = null;

    const session = await openSession(true, (phase) => {
      trace(`[DEBUG] ${kind} capture: ${phase === 'launch' ? 'launchContext' : 'newPage'} timed out after ${elevatedLaunchTimeoutMs}ms\n`);
      logger.info(`${kind}_token_launch_timeout`, phase === 'launch' ? { ms: elevatedLaunchTimeoutMs } : { ms: elevatedLaunchTimeoutMs, phase });
    });
    if (!session) return { ok: false, reason: 'launch_timeout' };
    const { ctx, page: p } = session;

    // Substrate-audience tokens can't use the Graph-audience validator
    // (audience is intentionally NOT graph.microsoft.com).
    const takeToken = (raw: string): void => {
      if (captured || !raw.startsWith('eyJ') || !isTokenFresh(raw)) return;
      captured = accessTokenUnsafe(raw);
      logger.info(`${kind}_token_captured`, { len: raw.length });
      trace(`[DEBUG] ${kind} token captured len=${raw.length}\n`);
    };
    const takeRegion = (url: string): void => {
      const region = capturedRegion ? null : parseChatsvcaggRegion(url);
      if (region === null) return;
      capturedRegion = region;
      logger.info(`${kind}_region_captured`, { region });
      trace(`[DEBUG] ${kind} region captured: ${region}\n`);
    };
    p.on('request', (req) => {
      if (captured && capturedRegion) return;
      const bearer = bearerOf(req);
      if (bearer?.appid !== BASIC_TEAMS_APP_ID || bearer.aud !== targetAud) return;
      takeToken(bearer.raw);
      takeRegion(req.url());
    });

    logger.info('browser_navigating', { url: TEAMS_WEB_URL, purpose: kind });
    trace(`[DEBUG] ${kind} capture: navigating to ${TEAMS_WEB_URL}\n`);
    const navigationFailed = !(await navigateTo(p, TEAMS_WEB_URL, `${kind} nav error`));

    const deadline = Date.now() + elevatedRecaptureTimeoutMs;
    while (Date.now() < deadline) {
      // Region URL empirically fires a beat AFTER the token mint, so a
      // token-only early-exit would leave us with the fallback region.
      // Keep waiting until BOTH are captured, OR the deadline expires —
      // at which point we ship what we have (token + 'emea' fallback).
      if (captured && capturedRegion) {
        trace(`[DEBUG] ${kind} capture: token + region found, closing\n`);
        await closeBrowserSession(p, ctx);
        return { ok: true, token: captured, region: capturedRegion };
      }
      await sleep(pollIntervalMs);
    }
    if (captured) {
      trace(`[DEBUG] ${kind} capture: token captured but no region URL within budget; falling back to ${DEFAULT_CHATSVCAGG_REGION}\n`);
      await closeBrowserSession(p, ctx);
      return { ok: true, token: captured, region: DEFAULT_CHATSVCAGG_REGION };
    }

    await closeBrowserSession(p, ctx);
    if (navigationFailed) {
      logger.info(`${kind}_token_navigation_failed`);
      return { ok: false, reason: 'navigation_failed' };
    }
    trace(`[DEBUG] ${kind} capture: deadline expired\n`);
    logger.info(`${kind}_token_capture_timeout`);
    return { ok: false, reason: 'sso_timeout' };
  };

  const acquireChatsvcaggToken = (): Promise<ChatsvcaggTokenResult> => acquireSubstrateToken('chatsvcagg', CHATSVCAGG_AUD);
  const acquireIc3Token = (): Promise<Ic3TokenResult> => acquireSubstrateToken('ic3', IC3_AUD);

  const close = async (): Promise<void> => {
    logger.info('browser_auth_close');
    await cleanup();
  };

  return { acquireElevatedToken, acquireChatsvcaggToken, acquireIc3Token, acquireBothTokens, close };
};

const defaultFileSystem = (): FileSystem => (typeof globalThis.Bun !== 'undefined' ? createBunFileSystem() : createNodeFileSystem());

// diagnostic: when `ASKMARCEL_TRACE=1` is set in the
// environment, wire the trace function to stderr AND echo every `.info`
// logger event through it. (browser-auth only ever logs at info level —
// warn/error are pass-through.) Lets a user capture the full
// browser-auth flow (launches, navigations, captures, cleanups) for bug
// reports without editing code.
const enableTraceFromEnv = (logger: Logger): { logger: Logger; trace?: TraceFn } => {
  if (process.env['ASKMARCEL_TRACE'] !== '1') return { logger };
  const trace: TraceFn = (m) => process.stderr.write(m);
  const wrapped: Logger = {
    ...logger,
    info: (event, meta) => {
      logger.info(event, meta);
      trace(`[INFO] ${event} ${meta === undefined ? '' : JSON.stringify(meta)}\n`);
    },
  };
  return { logger: wrapped, trace };
};

const createBrowserAuth = (deps: {
  logger: Logger;
  fs?: FileSystem;
  freshCachedToken?: () => Promise<string | null>;
  onProgress?: (line: string) => void;
  profileDir?: string;
}): BrowserAuth => {
  const { logger, trace } = enableTraceFromEnv(deps.logger);
  const fs = deps.fs ?? defaultFileSystem();
  return createBrowserAuthFromApi(createPlaywrightApi(playwrightLoader(fs)), {
    logger,
    fs,
    ...(trace ? { trace } : {}),
    ...(deps.freshCachedToken ? { freshCachedToken: deps.freshCachedToken } : {}),
    ...(deps.onProgress ? { onProgress: deps.onProgress } : {}),
    ...(deps.profileDir ? { profileDir: deps.profileDir } : {}),
  });
};

export { createBrowserAuth, createBrowserAuthFromApi, createPlaywrightApi, launchTimeoutMs, silentTimings };
export type {
  BothTokensResult,
  BrowserAuth,
  BrowserAuthApi,
  BrowserAuthConfig,
  BrowserTokenResult,
  ChatsvcaggTokenResult,
  Ic3TokenResult,
  ChromiumLike,
  ContextLike,
  ElevatedFailureReason,
  ElevatedTokenResult,
  PageLike,
  PlaywrightLoader,
  RequestLike,
  ResponseLike,
  SignInCaptureOptions,
};

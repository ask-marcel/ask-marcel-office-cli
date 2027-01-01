import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessToken, accessTokenUnsafe, SUBSTRATE_AUDIENCE } from '@ask-marcel/office-core/domain/access-token.ts';
import { decodeJwtPayload } from '@ask-marcel/office-core/domain/jwt-utils.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { SharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import { parseSharePointHost } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import type { TenantId } from '@ask-marcel/office-core/domain/tenant-id.ts';
import type { TokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import { tokenFingerprint } from '@ask-marcel/office-core/domain/token-fingerprint.ts';
import type { AtomicFileWrites, FileSystem, FileSystemError, HeldRoom } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { Logger } from '@ask-marcel/office-core/use-cases/ports/logger.ts';
import type { AuthError, AuthFailureCause, CachedTierInfo, KeepAlive, SessionEnd, SilentTry } from '../use-cases/ports/auth-session.ts';
import { SIGN_IN_NOT_RENEWED_CODE } from '../use-cases/ports/auth-session.ts';
import type { TokenIssuer, TokenRequest } from '../use-cases/ports/token-issuer.ts';
import type { TokenInfo, TokenReport, TokenReportError, TokenTierInfo } from '../use-cases/ports/token-report.ts';
import type { ElevatedFailureReason } from './browser-auth.ts';
import { REQUEST_TIMEOUT_LABEL, REQUEST_TIMEOUT_MS } from '@ask-marcel/office-core/infra/network-error.ts';
import type { LockPurpose, TokenCacheLock } from './token-cache-lock.ts';
import { CLAIM_LIMIT_MS } from './token-lock-removal.ts';
import { createSystemTokenCacheLock, MAX_HOLD_MS } from './token-cache-lock.ts';
import type { SecondaryTokenCommands } from '@ask-marcel/office-core/infra/token-source-needed-by.ts';
import { neededByNote, NO_SECONDARY_TOKEN_COMMANDS } from '@ask-marcel/office-core/infra/token-source-needed-by.ts';

// `started` is true from the moment before the window opens to the end of the try.
type SilentTryRecord = { readonly at: number; readonly needs_person: boolean; readonly failures: number; readonly started?: boolean; readonly doubtful?: boolean };

// The time of a record that stands for no try: no browser could open, and none did before.
const NO_TRY = 0;

// The record as the cache file holds it. A file that another version or a person
// changed can hold anything there, and it must not stop each run: a record that
// cannot be read is no failed try.
const silentTryOf = (stored: unknown): SilentTryRecord | undefined => {
  const { at, needs_person, failures, started, doubtful } = new Object(stored) as Readonly<Record<string, unknown>>;
  if (typeof at !== 'number' || typeof needs_person !== 'boolean' || at === NO_TRY) return undefined;
  const count = Number.isInteger(failures) ? Math.max(1, failures as number) : 1;
  return { at, needs_person, failures: count, started: started === true, doubtful: doubtful === true };
};

type CachedToken = {
  access_token: string;
  expires_on: number;
  refresh_token: string;
  /**
   * "Elevated" Graph token captured from a Microsoft web app whose
   * first-party identity is on the ODSP `logicalPermissions` allow-list
   * (e.g., M365ChatClient, OfficeHome). Used by historical-version
   * commands to fetch streamContent the Teams web client token can't.
   * Refresh path is re-capture (no refresh_token in this flow).
   */
  elevated_access_token?: string;
  elevated_expires_on?: number;
  /**
   * chatsvcagg-audience bearer: same Teams web client identity as
   * `access_token`, but minted for `chatsvcagg.teams.microsoft.com`
   * (the Teams chat-aggregator API). Used by `list-teams-chats-with-messages`
   * and siblings — endpoints that return chat metadata WITH recent
   * message bodies inlined, which Graph's `Chat.Read*`-gated endpoints
   * can't reach with the scopes the CLI's two existing tokens carry.
   * Same refresh model as elevated: re-capture via the persistent
   * browser profile.
   */
  chatsvcagg_access_token?: string;
  chatsvcagg_expires_on?: number;
  /**
   * The Teams substrate is region-routed under
   * `teams.microsoft.com/api/csa/<region>/api/...` (post-2026-05 host
   * migration). Captured from the first `/api/csa/<region>/` URL the
   * chatsvcagg bearer rides on during login. Absent in caches written
   * before the migration; readers fall back to `DEFAULT_CHATSVCAGG_REGION`.
   * Shared by both chatsvcagg and IC3 paths (regions match per tenant).
   */
  chatsvcagg_region?: string;
  /**
   * IC3-audience bearer (Teams web client appid, aud
   * `https://ic3.teams.office.com`). Used by `list-teams-chat-history`
   * to walk the paginated chat-message substrate at
   * `teams.microsoft.com/api/chatsvc/<region>/v1/users/ME/conversations/{id}/messages`,
   * unlocking reads beyond the 200-message chatsvcagg cap. Same
   * lifecycle / refresh model as chatsvcagg: cache → silent re-capture
   * via the persistent profile.
   */
  ic3_access_token?: string;
  ic3_expires_on?: number;
  /**
   * Graph tokens issued by a PARTNER tenant's authority, keyed by that
   * tenant's GUID. A signed-in user who is a guest in another tenant cannot
   * read its SharePoint on the home token — Graph answers `401
   * invalidAudienceUri: Invalid audience Uri '00000003-0000-0ff1-ce00-000000000000'`
   * (SharePoint Online's app id), because home-tenant Graph cannot mint an
   * SPO token for a foreign tenant. Redeeming the shared (FOCI) refresh token
   * against `login.microsoftonline.com/{tenantId}` yields a token that can.
   *
   * Keyed rather than flat because one session legitimately touches several
   * partner tenants. `Partial<Record<...>>` (not `Record<...>`) so the type
   * admits the missing key; read with `Object.hasOwn`, never `in`.
   *
   * Refresh model: same shared refresh_token as basic/chatsvcagg/ic3 (verified
   * 2026-07-16 — a guest-rotated RT still refreshes the HOME tenant, so ONE
   * shared RT slot is correct and per-tenant RT chains are not needed).
   */
  guest_tokens?: Partial<Record<string, { access_token: string; expires_on: number }>>;
  /**
   * SharePoint tokens, keyed by the SharePoint host they are good for
   * (`contoso-my.sharepoint.com` for a OneDrive, `contoso.sharepoint.com` for a
   * team site): the transcript of a meeting is read from its recording file,
   * which sits on one of the two. Same shared refresh token as the other tiers,
   * and the same `Object.hasOwn` read as `guest_tokens`.
   */
  sharepoint_tokens?: Partial<Record<string, { access_token: string; expires_on: number }>>;
  /**
   * The time (seconds since the epoch) of the browser sign-in that gave the
   * refresh token. Entra stops that refresh token about 24 hours later
   * (AADSTS700084, proven 2026-11-19), and a redemption does not move the
   * limit. Absent in a cache written before the time was kept: the end of the
   * session is then not known.
   */
  signed_in_at?: number;
  /** The last silent sign-in that gave no new session. The next new session removes it. */
  silent_try?: SilentTryRecord;
};
/**
 * Outcome of the elevated-token capture leg of the most recent
 * browser-acquired session. Read by `login.execute` to surface a
 * `{ elevated: 'captured' | 'failed', elevatedReason?: ... }` field on
 * the login response so an LLM consumer can predict whether the
 * elevated-dependent commands (chat metadata, historical-version
 * downloads) will work without invoking them.
 */
type ElevatedOutcome = { captured: true } | { captured: false; reason: ElevatedFailureReason | 'unknown_error' };

/**
 * The three browser sign-ins. `cached`: a session with no usable basic token; a
 * fresh token that another process saved ends it. `renew`: the full capture of
 * a plain `login` whose session cannot renew itself. `force`: `login --force`,
 * the one sign-in that clears the browser cookies.
 */
type SignInMode = 'cached' | 'renew' | 'force' | 'silent';

/** `force` and `renew` skip the cached token and its refresh, and open the browser. */
type SignInOptions = { readonly force?: boolean; readonly renew?: boolean };

type AuthManager = {
  getAccessToken: (options?: SignInOptions) => Promise<Result<AccessToken, AuthError>>;
  /**
   * Returns a Graph token issued for an app on Microsoft's ODSP
   * `logicalPermissions` allow-list. Falls through cache → re-capture
   * via headless Playwright. Used by the 3 historical-version commands.
   */
  getElevatedAccessToken: (options?: { readonly awaitSignIn?: boolean }) => Promise<Result<AccessToken, AuthError>>;
  /**
   * Returns a Graph token issued by a PARTNER tenant's authority, for a user
   * who is a guest there. Without it, every call against that tenant's
   * SharePoint dies at `401 invalidAudienceUri` — home-tenant Graph cannot mint
   * an SPO token for a foreign tenant. Cache -> headless redemption of the
   * shared refresh token; never a browser.
   */
  getGuestAccessToken: (tenantId: TenantId) => Promise<Result<AccessToken, AuthError>>;
  /**
   * Returns a chatsvcagg-audience token (same Teams web client identity
   * as `getAccessToken`, but issued for the chatsvcagg resource). Falls
   * through cache → re-capture via headless Playwright. Used by the
   * `list-teams-chats-with-messages` family of commands.
   */
  getChatsvcaggAccessToken: (options?: { readonly ignoreCache?: boolean }) => Promise<Result<AccessToken, AuthError>>;
  /**
   * Returns the regional segment used to construct chatsvcagg substrate
   * URLs (`teams.microsoft.com/api/csa/<region>/api/...`). Captured at
   * login from the first such URL the chatsvcagg bearer rides on. Falls
   * back to `DEFAULT_CHATSVCAGG_REGION` ('emea') when the cache is
   * either absent or pre-2026-05-migration. Synchronous on cache; calls
   * `getChatsvcaggAccessToken()` first if no cache exists so a region is
   * available immediately after login.
   */
  getChatsvcaggRegion: () => Promise<string>;
  /**
   * Returns an IC3-audience bearer (Teams web client identity, aud
   * `https://ic3.teams.office.com`). Falls through cache → re-capture
   * via headless Playwright. Used by `list-teams-chat-history` to walk
   * paginated chat-message history beyond the 200-message chatsvcagg cap.
   */
  getIc3AccessToken: (options?: { readonly ignoreCache?: boolean }) => Promise<Result<AccessToken, AuthError>>;
  /**
   * Redeem the shared refresh token for any COLD substrate tier, over HTTP, with
   * no browser on any path. `login` calls this so a warm-cache sign-in leaves all
   * four tiers usable; without it the two substrate tiers stay cold until some
   * Teams-chat command pays for them, and `login` reports them missing while
   * having done nothing about it.
   */
  warmSubstrateTokens?: () => Promise<void>;
  logout: () => Promise<Result<void, AuthError>>;
  /**
   * Inspect the elevated-capture outcome from the most recent
   * `acquireViaBrowser` invocation. Returns null if no browser-acquired
   * session has happened in this process (cache hit / refresh-only).
   */
  getLastElevatedOutcome: () => ElevatedOutcome | null;
  /**
   * Inspect the chatsvcagg-capture outcome from the most recent
   * `acquireViaBrowser` invocation. Same shape and lifetime semantics
   * as `getLastElevatedOutcome`.
   */
  getLastChatsvcaggOutcome: () => ElevatedOutcome | null;
  /**
   * Decode-only preflight for whether the *persisted* elevated
   * (M365ChatClient) token is present and still usable — the token the
   * historical-version download / convert commands need. Unlike
   * `getLastElevatedOutcome` (per-process, null in a fresh CLI invocation),
   * this reads the on-disk cache, so a separate `deep-scan` run can tell
   * "elevated available" from "run `login` first" without provoking a 403.
   * Optional: only the real manager implements it; a minimal fake omits it
   * and callers treat that as unavailable. Never captures or refreshes.
   */
  /**
   * The cached BASIC token, decoded by the token report and never acquired: no
   * refresh, no browser. The acquiring getter heals a dead session by opening
   * a browser and, when the persistent profile is already signed in, wiping it
   * so the grant re-fires (2026-09-02: a diagnostic did exactly that). A stale
   * token comes back as-is so its expiry can be reported; no cache at all is
   * `undefined`. It is the cache read behind `getTokenInfo`. Optional: a
   * bring-your-own-token manager has no cache, so it omits it.
   */
  getCachedBasicToken?: () => Promise<AccessToken | undefined>;
  /** Decode-only: does the token cache hold a refresh token? Never shows the token. */
  hasRefreshToken?: () => Promise<boolean>;
  getCachedElevatedInfo?: () => Promise<CachedTierInfo>;
  /**
   * Same decode-only preflight as `getCachedElevatedInfo`, for the chatsvcagg /
   * ic3 Teams-chat substrate tokens. Only `getTokenInfo` in this file reads
   * them now, and a later step removes them from this type.
   */
  getCachedChatsvcaggInfo?: () => Promise<CachedTierInfo>;
  getCachedIc3Info?: () => Promise<CachedTierInfo>;
  /** Decode-only: the predicted end of the sign-in session, or undefined when the cache holds no time of the sign-in. */
  getSessionEnd?: () => Promise<SessionEnd | undefined>;
  /** What `login --keep-alive` uses. A manager with no token cache or no browser omits it. */
  keepAlive?: KeepAlive;
};

/**
 * The manager this file builds: the `AuthManager` the Graph client takes, plus
 * the token report that `status` and the login summary read. The report stays
 * off `AuthManager`, so a bring-your-own-token caller of `createGraphClient`
 * does not have to supply it.
 *
 * `getTokenInfo` decodes the cached basic token (scopes, audience, expiry) and
 * gives one block for each of the other three tokens. It reads only the cache.
 * It does not refresh a token and it does not open a browser, thus an expired
 * token shows a negative `expiresInSeconds`. If the cache has no session, the
 * error has the code `not_authenticated`. Nothing here can be cancelled, so the
 * error is always `auth_failed`.
 */
type AuthLadder = AuthManager & TokenReport;

/**
 * The ladder as the `token` helper uses it: the manager, plus the token issuer
 * port. Kept off `AuthLadder` so the fakes of the manager do not have to supply
 * it.
 */
type TokenLadder = AuthLadder & TokenIssuer;

/**
 * Builds an AuthManager configured for an interactive `login` run — unlike
 * the command-path manager it may recapture the secondary (elevated /
 * chatsvcagg / ic3) tokens via the browser. The composition root hands the
 * CLI a factory rather than a single pre-built manager — keeping the concrete
 * `createAuthManager` wiring (cache path, env) out of `cli.ts` and the action
 * testable with an injected fake.
 */
type LoginAuthFactory = () => AuthLadder;

const CLIENT_ID = '5e3ce6c0-2b1f-4285-8d4b-75ee78787346';
const SCOPES = 'https://graph.microsoft.com/.default openid profile offline_access';
const SPA_ORIGIN = 'https://teams.microsoft.com';
/**
 * Fallback region when no `chatsvcagg_region` is persisted (pre-2026-05
 * caches, or a chatsvcagg capture that never saw a `/api/csa/<region>/`
 * URL). `emea` matches the only region we've empirically tested — the
 * use-case will surface a clear `HTTP 404 …` from the new substrate if
 * an AMER/APAC tenant ends up here, which is preferable to refusing to
 * issue the call at all.
 */
const DEFAULT_CHATSVCAGG_REGION = 'emea';

// Substrate resource audiences. The Teams web client (CLIENT_ID) is consented
// for all three (it mints them in-browser), so the shared refresh_token
// redeems for each by requesting `${resource}/.default` at the token endpoint.
const CHATSVCAGG_RESOURCE = SUBSTRATE_AUDIENCE.chatsvcagg;
const IC3_RESOURCE = SUBSTRATE_AUDIENCE.ic3;

// Decode the scopes granted to a cached token from its `scp` claim (space-separated).
// Empty when the token is absent or carries no `scp` (decodeJwtPayload returns {} on
// any malformed input). Used by the per-tier preflight getters so status can
// list what each token can actually do.
const decodeScopes = (token: string | undefined): ReadonlyArray<string> => {
  if (!token) return [];
  const scp = decodeJwtPayload(token)['scp'];
  return typeof scp === 'string' ? scp.split(' ').filter((s) => s.length > 0) : [];
};

// Recovery hints attached to an UNAVAILABLE tier so a bare `scopes: []` on a
// missing token reads as "not captured yet", not "this token has no scopes".
const TIER_REASON_INTERACTIVE =
  'not cached (absent or expired) — run `{auth-bin} login` to re-capture it (the login command self-escalates to the browser re-capture when it is missing); the elevated token carries no refresh token of its own';
const TIER_REASON_AUTOMATIC =
  'not cached — self-heals on the next Teams-chat command from the shared refresh token until the sign-in session ends (about 24 hours after the browser sign-in), or run `{auth-bin} login --force`';
const TIER_REASON_SESSION_ENDED =
  'not cached (absent or expired), and the sign-in session ended: Microsoft limits it to about 24 hours after the browser sign-in, so the shared refresh token cannot renew this token. Run `{auth-bin} login`: a plain login starts a new session.';
const TIER_REASON_NO_REFRESH_TOKEN =
  'not cached (absent or expired), and the token cache holds no refresh token, so this token cannot renew itself. Run `{auth-bin} login`: it captures every token and a new refresh token.';

// How a tier renews, and the reason that a missing one gives.
type TierRoute = { readonly refresh: TokenTierInfo['refresh']; readonly reason: string };
const ELEVATED_ROUTE: TierRoute = { refresh: 'interactive', reason: TIER_REASON_INTERACTIVE };
const SELF_HEAL_ROUTE: TierRoute = { refresh: 'automatic', reason: TIER_REASON_AUTOMATIC };
const NO_REFRESH_TOKEN_ROUTE: TierRoute = { refresh: 'interactive', reason: TIER_REASON_NO_REFRESH_TOKEN };
const SESSION_ENDED_ROUTE: TierRoute = { refresh: 'interactive', reason: TIER_REASON_SESSION_ENDED };

// Entra stops the refresh token of the Teams client (a single-page app) this
// long after the browser sign-in that gave it. The texts say "about 24 hours".
const SIGN_IN_SESSION_SECONDS = 24 * 60 * 60;

// The route of the two substrate tiers: they renew themselves only while the
// cache holds the refresh token and the sign-in session did not end.
const substrateRoute = (refreshTokenCached: boolean, session: SessionEnd | undefined): TierRoute => {
  if (!refreshTokenCached) return NO_REFRESH_TOKEN_ROUTE;
  if (session !== undefined && session.endsInSeconds <= 0) return SESSION_ENDED_ROUTE;
  return SELF_HEAL_ROUTE;
};

const buildTier = (info: Omit<TokenTierInfo, 'refresh' | 'reason'>, route: TierRoute): TokenTierInfo => {
  if (info.available) return { ...info, refresh: route.refresh };
  return { ...info, refresh: route.refresh, reason: route.reason };
};

// Fail-fast (no browser) message for the secondary-token getters, used on the
// command path only AFTER the headless refresh (`refreshSubstrateToken`) has
// been tried and could not produce a token (no cached RT, or AAD rejected the
// redemption). A browser recapture per command is off-limits — the CLI runs one
// process per command and the recaptures open a visible window — so the remedy
// is an interactive `login`. (The elevated token has no HTTP-refresh path at
// all — different appid — so it always lands here on the command path.)
/**
 * The remedy is NOT identical across the three secondary tiers, though this
 * message used to claim it was.
 *
 * chatsvcagg / ic3 ride the shared refresh token and self-heal headlessly, so
 * they only reach this fail-fast once the RT itself is gone — and a plain
 * `login` genuinely fixes that.
 *
 * Elevated carries NO refresh token of its own: it exists only via the browser
 * dance. A plain `login` that finds a valid basic token used to return on the
 * cache rung without re-capturing it — a loop with no exit — so this message
 * once demanded `--force`. `login.execute` closed that loop: the login command
 * now inspects the cached elevated token and self-escalates to the forced
 * browser re-capture when it is missing, so a plain `login` recovers elevated
 * too. The remedy points there, and the message names `status` for
 * preflight so an unattended agent can re-auth up front rather than discover the
 * lapse mid-run.
 */
const failFastSecondaryMessage = (token: string, commands: ReadonlyArray<string>, remedy: string): string =>
  `${token} token is expired or was not captured at login. ${remedy} — the CLI does not open a browser per command for this token. Preflight token validity with \`{auth-bin} status\` (no Graph call) before a long unattended run.${neededByNote(commands, 'it')}`;

// The command names quoted in the secondary-token error messages, per token
// kind (SecondaryTokenCommands, token-source-needed-by.ts). The composition root
// derives them from the command registry (`needsElevatedToken` /
// `needsSubstrateToken` flags) and injects them. A caller that injects none gets
// messages that name the token only: auth knows which tokens exist, not which
// commands need them, and the hard-coded default that used to stand in had
// already drifted from the registry.

const RECAPTURE_VIA_LOGIN = 'Run `{auth-bin} login` to (re)capture it';

// Entra's codes for a refresh token past the end of its sign-in session.
// AADSTS700084: the refresh token of a single-page app lives about 24 hours from
// the browser sign-in, and a redemption does not move that limit (proven
// 2026-11-19). AADSTS70043: a sign-in frequency policy of the tenant ends the
// session earlier (a user measured about 4 hours, 2026-11-26).
const SESSION_ENDED_AADSTS: ReadonlyArray<string> = ['AADSTS700084', 'AADSTS70043'];

// The fail-fast text when Entra refused the redemption for that cause. It comes
// from the result of the redemption, not from the logger, so the token helper
// (whose logger is silent) gives it too.
const sessionEndedMessage = (refused: string): string =>
  `The sign-in session ended, so Entra refused to renew ${refused}. Microsoft limits the sign-in session of this client to about 24 hours after the browser sign-in, and a sign-in policy of your organization can make it shorter. A renewal does not move that limit. Run \`{auth-bin} login\` in a terminal: a plain login starts a new session. If that login opens no browser, run \`{auth-bin} login --renew\`. A command does not open a browser for this.`;
const RECAPTURE_ELEVATED_VIA_LOGIN =
  'It carries no refresh token of its own, so re-capture it with `{auth-bin} login`: the login command self-escalates to a browser sign-in when the elevated token is missing. That sign-in needs a host with a display and may prompt, so unlike the other tiers this one cannot be refreshed non-interactively (a warm token cache does not imply warm browser-profile cookies).';

// Stable machine-readable code for the secondary-token fail-fast (elevated /
// chatsvcagg / ic3), so an agent can branch on `errorCode` instead of
// substring-matching the human message. The message names which token, which
// commands, and the tier-specific remedy.
const SECONDARY_TOKEN_UNAVAILABLE_CODE = 'secondary_token_unavailable';
const REGION_UNREADABLE_MESSAGE = 'The token cache could not be read for the Teams region, so no token was handed out.';

// Machine-readable code + message for the BASIC-token fail-fast on the command
// path. When the cached basic token is absent/expired AND its refresh fails, the
// only remaining rung is an interactive browser sign-in — a 5-minute poll that a
// headless agent can never complete, so `get-user` (and every command) hung for
// minutes rather than erroring (reported 2026-07-19). On a non-interactive run
// (`acquireBasicViaBrowser: false`, wired from the absence of a TTY) we fail fast
// here instead; an interactive terminal keeps the auto-browser, and the explicit
// `login` command always has it.
const NOT_AUTHENTICATED_CODE = 'not_authenticated';

// The token report has nothing to decode when the cache has no basic token.
const NO_CACHED_SESSION_MESSAGE = 'Not signed in: there is no cached token to inspect. Run `{auth-bin} login`.';

// A token the CLI obtained but could not save. Reported as itself, never as a
// missing sign-in: Entra single-uses the refresh token, so a redemption whose
// rotated refresh token was not saved leaves a spent one on disk, and the next
// command dead-ends in a login unless this one says why.
const CACHE_UNWRITABLE_CODE = 'token_cache_unwritable';

// The room held for the next save, above the size of the cache as it is: for the
// new tokens of one answer, which are a few KB each.
const ROOM_FOR_NEW_TOKENS = 64 * 1024;
// The longest time that a lock counts. An older temp file is of a process that ended, or
// of one that slept: that one saves with a normal write.
const LEFT_TEMP_AGE_MS = Math.max(...Object.values(MAX_HOLD_MS));
const NOTHING_ASKED = 'Microsoft was not asked for a new token. The sign-in stays as it was.';
const detailOf = (error: FileSystemError): string => ('message' in error ? error.message : error.type);

// Another process holds the token-cache lock (signing in, refreshing, signing
// out) past this call's wait budget. Reported as itself too: "run login" would
// start a second sign-in on top of the one in progress.
const SIGN_IN_IN_PROGRESS_CODE = 'sign_in_in_progress';

// The two failures a caller reports as they are, rather than trying the next
// rung of the ladder (a browser, or the generic "run login" message).
const isReportedAsIs = (error: AuthError): boolean => error.type === 'auth_failed' && (error.code === CACHE_UNWRITABLE_CODE || error.code === SIGN_IN_IN_PROGRESS_CODE);
const mustReportAsIs = (r: Result<unknown, AuthError>): boolean => !r.ok && isReportedAsIs(r.error);

// A result that ends the call: a token, or one of the two failures above. Any
// other failure goes on to the next rung, or to the fail-fast of its tier.
const settles = (r: Result<AccessToken, AuthError>): boolean => r.ok || mustReportAsIs(r);

// The code of a redemption that Entra refused because the sign-in session
// ended. Undefined for a redemption that passed, or failed for another cause.
const sessionEndCode = (r: Result<unknown, AuthError> | undefined): string | undefined =>
  r !== undefined && !r.ok && r.error.type === 'auth_failed' && r.error.cause === 'session_ended' ? r.error.aadsts : undefined;

// How long a call waits for the lock: up to a whole sign-in where a person can
// see what is going on (a terminal, `login`), twenty seconds for an agent.
const LOCK_WAIT_INTERACTIVE_MS = 7 * 60_000;
const LOCK_WAIT_UNATTENDED_MS = 20_000;
const HOLDER_ACTIVITY: Readonly<Record<LockPurpose | 'unknown', string>> = {
  browser: 'signing in',
  refresh: 'refreshing its tokens',
  logout: 'signing out',
  unknown: 'using the token cache',
};

const signInMode = (options: SignInOptions | undefined): SignInMode => {
  if (options?.force === true) return 'force';
  return options?.renew === true ? 'renew' : 'cached';
};

// Two Graph tokens of the same account: the same object id in the same tenant.
// A token without these claims never matches, so the caller replaces rather
// than merges.
const sameAccount = (cachedAccess: string | undefined, access: string): boolean => {
  if (!cachedAccess) return false;
  const before = decodeJwtPayload(cachedAccess);
  const after = decodeJwtPayload(access);
  return typeof before['oid'] === 'string' && before['oid'] === after['oid'] && typeof before['tid'] === 'string' && before['tid'] === after['tid'];
};
const MICROSOFT_SIGN_IN = 'https://login.microsoftonline.com';
const DISCOVERY_URL = `${MICROSOFT_SIGN_IN}/common/v2.0/.well-known/openid-configuration`;
const REACH_TIMEOUT_MS = 10_000;
const NO_ANSWER: AuthError = {
  type: 'auth_failed',
  message: 'Microsoft gave no usable answer, so the sign-in was not checked this time. The network or the service can be down. No window opened, and a later run tries again.',
  code: SIGN_IN_NOT_RENEWED_CODE,
};
const NOT_AUTHENTICATED_MESSAGE =
  'Not signed in, or the cached session expired and its refresh failed. This command does not open a sign-in browser — run `{auth-bin} login` (on a machine with a browser) first, then retry. Preflight with `{auth-bin} status` (no Graph call).';

type FetchFn = (url: string, init?: RequestInit) => Promise<Response>;

// What the token endpoint answers a redemption. Each field may be missing (the
// callers check what they need), but none may be of another type.
type TokenAnswer = { readonly access_token?: string; readonly expires_in?: number; readonly refresh_token?: string };

const absentOr = (value: unknown, type: 'string' | 'number'): boolean => value === undefined || typeof value === type;

const isObject = (body: unknown): body is Record<string, unknown> => typeof body === 'object' && body !== null && !Array.isArray(body);

// The answers of the token endpoint that mean "this refresh token is no longer
// good". Another failure (a service that is down, a page of a hotel network)
// says nothing about the sign-in session.
const REFUSED_GRANTS: ReadonlyArray<string> = ['invalid_grant', 'interaction_required', 'login_required', 'consent_required'];

const refusalCause = ({ error, aadsts }: RefusalCodes): { readonly cause?: AuthFailureCause; readonly aadsts?: string } => {
  const ended = SESSION_ENDED_AADSTS.find((code) => code === aadsts);
  if (ended !== undefined) return { cause: 'session_ended', aadsts: ended };
  return REFUSED_GRANTS.includes(error ?? '') ? { cause: 'refused' } : {};
};

const wasRefused = (r: Result<unknown, AuthError>): boolean => !r.ok && r.error.type === 'auth_failed' && r.error.cause !== undefined;

const isTokenAnswer = (body: unknown): body is TokenAnswer => {
  if (!isObject(body)) return false;
  return absentOr(body['access_token'], 'string') && absentOr(body['expires_in'], 'number') && absentOr(body['refresh_token'], 'string');
};

// Entra has already used up the old refresh token when it answers, so a new one
// must reach the cache also when another field is odd. Next to a new one, a field
// of another type counts as missing: the tier saves the new refresh token, and
// refuses a missing access token after that. A missing lifetime is 0, so a guest
// or SharePoint token serves one command; the basic and chat tokens go by the
// `exp` inside the token. A lifetime in digits as text is a number.
const lifetimeOf = (seconds: unknown): unknown => (typeof seconds === 'string' && /^\d+$/.test(seconds) ? Number(seconds) : seconds);

const withOddFieldsRead = (body: unknown): unknown => {
  if (!isObject(body)) return body;
  const { access_token: access, expires_in: seconds, refresh_token: rotated, ...rest } = body;
  const hasRotated = typeof rotated === 'string' && rotated !== '';
  const lifetime = lifetimeOf(seconds);
  return {
    ...rest,
    access_token: hasRotated && typeof access !== 'string' ? undefined : access,
    expires_in: hasRotated && typeof lifetime !== 'number' ? undefined : lifetime,
    refresh_token: rotated,
  };
};

// A 200 can still carry a proxy's page or a cut-off answer, and that text can
// hold a token, so the error names the status and never the body or the
// parser's message (which quotes the body). The request's deadline also covers
// the body, so a body that stalls past it is a slow endpoint, not a bad answer.
const readTokenAnswer = async (res: Response): Promise<Result<TokenAnswer, AuthError>> => {
  let body: unknown;
  try {
    body = withOddFieldsRead(await res.json());
  } catch (e) {
    const problem = e instanceof Error && e.name === 'TimeoutError' ? `did not arrive within ${REQUEST_TIMEOUT_LABEL}` : 'could not be read as JSON';
    return err({ type: 'auth_failed', message: `refresh failed (${res.status}): its answer ${problem}` });
  }
  if (!isTokenAnswer(body)) return err({ type: 'auth_failed', message: `refresh failed (${res.status}): its answer is not a token response` });
  return ok(body);
};

// The two codes of a refusal from the token endpoint: `error` (`invalid_grant`)
// and the AADSTS number in its description (AADSTS700084 is a single-page-app
// refresh token past its fixed 24 h life). The rest of the body (trace id,
// correlation id, description text) is never kept. An `error` that is not a
// plain lower-case code can hold anything a proxy put there, so it is dropped.
type RefusalCodes = { readonly error?: string; readonly aadsts?: string };

const refusalCodes = async (res: Response): Promise<RefusalCodes> => {
  let body: unknown;
  try {
    body = await res.json();
  } catch {
    return {};
  }
  if (typeof body !== 'object' || body === null) return {};
  const fields = body as Record<string, unknown>;
  const error = typeof fields['error'] === 'string' && /^[a-z_]+$/.test(fields['error']) ? fields['error'] : undefined;
  const aadsts = typeof fields['error_description'] === 'string' ? /\bAADSTS\d+\b/.exec(fields['error_description'])?.[0] : undefined;
  return { ...(error === undefined ? {} : { error }), ...(aadsts === undefined ? {} : { aadsts }) };
};

// The form of the audience of a SharePoint token for `host`, as a class from a
// closed set: a refusal names the class, never the value (which holds a host or
// a tenant id). The first four are the forms Entra may give for the SharePoint
// resource of the host; any other is not kept. The live probe of the redemption
// sets the form Entra really gives; change the accepted set here only.
const SHAREPOINT_APP_ID = '00000003-0000-0ff1-ce00-000000000000';
type AudienceClass =
  | 'url_of_the_host'
  | 'app_id_alone'
  | 'app_id_at_tenant'
  | 'app_id_with_host_at_tenant'
  | 'url_of_another_host'
  | 'app_id_with_another_host'
  | 'another_audience'
  | 'no_audience';
const ACCEPTED_AUDIENCES: ReadonlyArray<AudienceClass> = ['url_of_the_host', 'app_id_alone', 'app_id_at_tenant', 'app_id_with_host_at_tenant'];

const appIdAudienceClass = (aud: string, host: SharePointHost): AudienceClass => {
  if (aud === SHAREPOINT_APP_ID) return 'app_id_alone';
  if (aud.startsWith(`${SHAREPOINT_APP_ID}@`)) return 'app_id_at_tenant';
  if (aud.startsWith(`${SHAREPOINT_APP_ID}/${host}@`)) return 'app_id_with_host_at_tenant';
  return aud.startsWith(`${SHAREPOINT_APP_ID}/`) ? 'app_id_with_another_host' : 'another_audience';
};

const audienceClass = (aud: unknown, host: SharePointHost): AudienceClass => {
  if (typeof aud !== 'string') return 'no_audience';
  if (aud === `https://${host}`) return 'url_of_the_host';
  if (aud.startsWith(SHAREPOINT_APP_ID)) return appIdAudienceClass(aud, host);
  return /^https:\/\/[a-z0-9-]+\.sharepoint\.com$/i.test(aud) ? 'url_of_another_host' : 'another_audience';
};

// The tier a redemption is for, named in its failure event. A guest call is
// named `guest`, never by its tenant.
type RedemptionTier = 'basic' | 'chatsvcagg' | 'ic3' | 'guest' | 'sharepoint';
const substrateTierOf = (resource: string): RedemptionTier => (resource === IC3_RESOURCE ? 'ic3' : 'chatsvcagg');

// The rungs of the ladder that need a browser. auth-browser.ts supplies them to
// a session allowed to open one; a rung left out fails fast with the "run login"
// message instead.
type BrowserRungs = {
  readonly signIn?: (mode: SignInMode) => Promise<Result<AccessToken, AuthError>>;
  readonly signInSilently?: KeepAlive['signInSilently'];
  readonly recaptureElevated?: (options?: { readonly awaitSignIn?: boolean }) => Promise<Result<AccessToken, AuthError>>;
  readonly recaptureChatsvcagg?: () => Promise<Result<AccessToken, AuthError>>;
  readonly recaptureIc3?: () => Promise<Result<AccessToken, AuthError>>;
  readonly close: () => Promise<void>;
  readonly lastElevatedOutcome: () => ElevatedOutcome | null;
  readonly lastChatsvcaggOutcome: () => ElevatedOutcome | null;
};

// What a browser rung may do with the token cache: save what it captured, under
// the machine-wide lock.
type TokenCacheAccess = {
  readonly underLock: <T>(purpose: LockPurpose, task: () => Promise<Result<T, AuthError>>) => Promise<Result<T, AuthError>>;
  readonly holdRoomToSave: () => Promise<Result<void, AuthError>>;
  readonly persistTeams: (access: AccessToken, refresh: string | null, elevated?: AccessToken | null) => Promise<Result<void, AuthError>>;
  readonly persistElevated: (elevated: AccessToken) => Promise<Result<void, AuthError>>;
  readonly persistChatsvcagg: (chatsvcagg: AccessToken, region: string) => Promise<Result<void, AuthError>>;
  readonly persistIc3: (ic3: AccessToken, region: string) => Promise<Result<void, AuthError>>;
  readonly redeemMissedSubstrateAtLogin: (chatsvcaggCaptured: boolean, ic3Captured: boolean) => Promise<void>;
  readonly readSignInMarks: () => Promise<SignInMarks>;
  readonly persistSilentTry: (outcome: SilentOutcome) => Promise<Result<void, AuthError>>;
};

// What tells a silent sign-in that another process renewed the session, or
// tried to, while this one waited for the lock.
type SignInMarks = { readonly signedIn: boolean; readonly session: SessionEnd | undefined; readonly lastTry: SilentTry | undefined };
// With no `at`, the try was now.
type SilentOutcome = Omit<SilentTryRecord, 'at'> & { readonly at?: number };

// What the ladder runs on. `fetchFn` defaults to the global and `lock` to the
// machine-wide lock beside the cache; see createAuthManagerFromApi.
type AuthLadderDeps = {
  readonly cachePath: string;
  readonly browserProfileDir: string;
  readonly logger: Logger;
  readonly fs: FileSystem & AtomicFileWrites;
  readonly secondaryTokenCommands?: SecondaryTokenCommands;
  // A person is watching this session (a terminal, `login`): a call waits for
  // the lock as long as a whole sign-in, not twenty seconds.
  readonly interactive: boolean;
  readonly fetchFn?: FetchFn;
  readonly lock?: TokenCacheLock;
  readonly browserRungs?: (cache: TokenCacheAccess) => BrowserRungs;
};

// The recovery ladder over the token cache: the cached token, a refresh-token
// redemption, then a browser rung or a fail-fast "run login". Built by
// auth-browser.ts, which owns the browser.
const createAuthLadder = (deps: AuthLadderDeps): TokenLadder => {
  const { cachePath, browserProfileDir, logger, fs } = deps;
  const secondaryTokenCommands = deps.secondaryTokenCommands ?? NO_SECONDARY_TOKEN_COMMANDS;
  const fetchFn = deps.fetchFn ?? globalThis.fetch;
  const lock = deps.lock ?? createSystemTokenCacheLock(fs, `${cachePath}.lock`);
  const lockWaitMs = deps.interactive ? LOCK_WAIT_INTERACTIVE_MS : LOCK_WAIT_UNATTENDED_MS;
  // The room is held and given back under the lock, so one process holds it at a time.
  let room: HeldRoom | undefined;
  const givingRoomBack = async <T>(task: () => Promise<T>): Promise<T> => {
    try {
      return await task();
    } finally {
      await room?.release();
      room = undefined;
    }
  };

  const underLock = async <T>(purpose: LockPurpose, task: () => Promise<Result<T, AuthError>>): Promise<Result<T, AuthError>> => {
    const locked = await lock.withLock(purpose, lockWaitMs, async () => givingRoomBack(task));
    if (locked.ok) return locked.value;
    if (locked.error.type === 'lock_failed') {
      return err({ type: 'auth_failed', message: `the token-cache lock could not be taken (${locked.error.message}), so ${NOTHING_ASKED}`, code: CACHE_UNWRITABLE_CODE });
    }
    const waited = Math.round(lockWaitMs / 1000);
    const { claim, purpose: held } = locked.error;
    return err({
      type: 'auth_failed',
      message:
        claim === undefined
          ? `Another {auth-bin} process is ${HOLDER_ACTIVITY[held]}; this call waited ${waited} s for it. Retry once it finishes.`
          : `The token cache is blocked by the file ${claim}, which a {auth-bin} process left there; this call waited ${waited} s. It stops blocking by itself ${CLAIM_LIMIT_MS / 60_000} minutes after it was made, so retry then. To go on now, stop all programs that use Ask Marcel and delete that file.`,
      code: SIGN_IN_IN_PROGRESS_CODE,
    });
  };

  const readCache = async (): Promise<CachedToken | null> => {
    const r = await fs.readJson<CachedToken>(cachePath);
    return r.ok ? r.value : null;
  };

  // The refresh token a sign-in keeps when its capture has none. The warn event
  // says if one was kept, and holds no token and no tenant id.
  const keptRefreshToken = (kept: Partial<CachedToken>): string => {
    const refreshToken = kept.refresh_token ?? '';
    logger.warn('auth.refresh.not_captured', { kept: refreshToken !== '' });
    return refreshToken;
  };

  // A self-heal needs the shared refresh token. When a session has none, the
  // redemption is skipped, and this warn event tells it: without it, the skip
  // was silent at every log level (2026-11-18). No cache at all is no session,
  // so it has no event.
  const holdsRefreshToken = (cached: CachedToken | null, tier: RedemptionTier): cached is CachedToken => {
    if (cached?.refresh_token) return true;
    if (cached !== null) logger.warn('auth.refresh.redeem_skipped', { tier, reason: 'no_refresh_token' });
    return false;
  };

  // The cache holds access and refresh tokens: replaced in one atomic step, so
  // a concurrent reader never sees half a file, and owner-only from the first
  // byte. A failed save is an error the caller reports (see CACHE_UNWRITABLE_CODE).
  const writeCache = async (next: CachedToken): Promise<Result<void, AuthError>> => {
    const written = await writeWithoutRoom(next);
    return written.ok || (await room?.save(JSON.stringify(next)))?.ok !== true ? written : ok(undefined);
  };

  // For a save that holds no new key: it leaves the held room for the one that does.
  const writeWithoutRoom = async (next: CachedToken): Promise<Result<void, AuthError>> => {
    const written = await fs.writeTextAtomic(cachePath, JSON.stringify(next), 0o600);
    if (written.ok) return ok(undefined);
    return err({ type: 'auth_failed', message: `the token cache could not be saved (${detailOf(written.error)})`, code: CACHE_UNWRITABLE_CODE });
  };

  // Microsoft is asked for a new refresh token only when there is room to save it:
  // with a full disk the answer would be lost, and the old refresh token is spent.
  const holdRoomToSave = async (): Promise<Result<void, AuthError>> => {
    await fs.deleteLeftTemps(cachePath, LEFT_TEMP_AGE_MS);
    const size = Buffer.byteLength(JSON.stringify(await readCache()));
    const held = await fs.holdRoom(cachePath, size + ROOM_FOR_NEW_TOKENS, 0o600);
    if (!held.ok) {
      const message = `the token cache could not be saved (${detailOf(held.error)}), so ${NOTHING_ASKED}`;
      return err({ type: 'auth_failed', message, code: CACHE_UNWRITABLE_CODE });
    }
    room = held.value;
    return ok(undefined);
  };

  // Entra single-uses the refresh token, so this process redeems it one call at
  // a time: a redemption queued behind another must spend the refresh token
  // that one saved, never the spent one both read before. Every task re-reads
  // the cache when its turn comes.
  const settled = (): void => undefined;
  let redemptionTail: Promise<void> = Promise.resolve();
  const oneRedemptionAtATime = <T>(task: () => Promise<T>): Promise<T> => {
    const run = redemptionTail.then(task);
    redemptionTail = run.then(settled, settled);
    return run;
  };

  // A sign-in keeps the other tokens of the SAME account (its chat, guest and
  // elevated tokens are still good) and drops everything of another account, so
  // one account's Graph token never sits next to another's chat token.
  // A capture can give a Graph token with no refresh token. Then the refresh
  // token of the same account stays, because an empty one stops every self-heal.
  // A new refresh token starts a new sign-in session, so its time is kept; a
  // kept refresh token keeps the time of its own sign-in.
  const persistTeams = async (access: AccessToken, refresh: string | null, elevated?: AccessToken | null): Promise<Result<void, AuthError>> => {
    const existing = await readCache();
    const kept: Partial<CachedToken> = existing !== null && sameAccount(existing.access_token, access) ? existing : {};
    const claims = decodeJwtPayload(access);
    const exp = claims.exp as number | undefined;
    const captured = refresh !== null && refresh !== '';
    const refreshToken = captured ? refresh : keptRefreshToken(kept);
    const signedIn = captured ? { signed_in_at: Math.floor(Date.now() / 1000), silent_try: undefined } : {};
    const cached: CachedToken = { ...kept, access_token: access, expires_on: exp ?? 0, refresh_token: refreshToken, ...signedIn };
    if (elevated) {
      const elevatedClaims = decodeJwtPayload(elevated);
      const elevatedExp = elevatedClaims.exp as number | undefined;
      cached.elevated_access_token = elevated;
      cached.elevated_expires_on = elevatedExp ?? 0;
    }
    return writeCache(cached);
  };

  const readSignInMarks = async (): Promise<SignInMarks> => {
    const record = silentTryOf((await readCache())?.silent_try);
    const session = await getSessionEnd();
    const signedIn = (await getCachedBasicToken()) !== undefined;
    if (record === undefined) return { signedIn, session, lastTry: undefined };
    const { at, needs_person, failures, started = false, doubtful = false } = record;
    return { signedIn, session, lastTry: { secondsAgo: Math.floor(Date.now() / 1000) - at, needsPerson: needs_person, failures, started, doubtful } };
  };

  // Written so that the next runs pause (`login --keep-alive`). With no cache
  // there is no sign-in to pause for: a logout removed it.
  const persistSilentTry = async (outcome: SilentOutcome): Promise<Result<void, AuthError>> => {
    const existing = await readCache();
    if (existing === null) return ok(undefined);
    return writeWithoutRoom({ ...existing, silent_try: { at: Math.floor(Date.now() / 1000), ...outcome } });
  };

  const persistElevated = async (elevated: AccessToken): Promise<Result<void, AuthError>> => {
    const existing = (await readCache()) ?? { access_token: '', expires_on: 0, refresh_token: '' };
    const elevatedClaims = decodeJwtPayload(elevated);
    const elevatedExp = elevatedClaims.exp as number | undefined;
    const next: CachedToken = { ...existing, elevated_access_token: elevated, elevated_expires_on: elevatedExp ?? 0 };
    return writeCache(next);
  };

  const persistChatsvcagg = async (chatsvcagg: AccessToken, region: string): Promise<Result<void, AuthError>> => {
    const existing = (await readCache()) ?? { access_token: '', expires_on: 0, refresh_token: '' };
    const claims = decodeJwtPayload(chatsvcagg);
    const exp = claims.exp as number | undefined;
    const next: CachedToken = {
      ...existing,
      chatsvcagg_access_token: chatsvcagg,
      chatsvcagg_expires_on: exp ?? 0,
      chatsvcagg_region: region,
    };
    return writeCache(next);
  };

  const persistIc3 = async (ic3: AccessToken, region: string): Promise<Result<void, AuthError>> => {
    const existing = (await readCache()) ?? { access_token: '', expires_on: 0, refresh_token: '' };
    const claims = decodeJwtPayload(ic3);
    const exp = claims.exp as number | undefined;
    const next: CachedToken = {
      ...existing,
      ic3_access_token: ic3,
      ic3_expires_on: exp ?? 0,
      // IC3 shares the chatsvcagg region (regions match per tenant). Persist
      // it whether or not a chatsvcagg capture also produced a region — this
      // path may run standalone (e.g. cached IC3 expired but chatsvcagg fine).
      chatsvcagg_region: region,
    };
    return writeCache(next);
  };

  /**
   * The one place this process redeems a refresh token. Three callers need the
   * identical dance against different authorities and scopes — the basic Graph
   * refresh (`/common`), the substrate tiers (`/common`, non-Graph audience),
   * and a partner tenant's guest token (`/{tenantId}`) — so the POST lives here
   * once (Rule of Three) rather than a fourth time at the next tier.
   *
   * `Origin` is NOT optional. The Teams client is registered as a Single-Page
   * Application, and Entra refuses SPA refresh-token redemption that does not
   * arrive as a cross-origin request: `AADSTS9002327`. It fails BEFORE the grant
   * is evaluated, so a missing Origin looks like "the tenant refused you" rather
   * than "the header is absent".
   *
   * The deadline is new to all three callers: `auth.ts` previously set none, so a
   * hung token endpoint hung the CLI with no upper bound (rule 29). Extracting
   * these into a single fetch made a per-caller exception arbitrary.
   */
  const redeemRefreshToken = async (
    refreshTokenValue: string,
    authority: string,
    scope: string,
    tier: RedemptionTier
  ): Promise<Result<{ readonly accessToken: string; readonly expiresIn: number; readonly refreshToken: string | undefined }, AuthError>> => {
    const held = await holdRoomToSave();
    if (!held.ok) return held;
    const body = new URLSearchParams({ client_id: CLIENT_ID, grant_type: 'refresh_token', refresh_token: refreshTokenValue, scope });
    let res: Response;
    try {
      res = await fetchFn(`https://login.microsoftonline.com/${authority}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded', Origin: SPA_ORIGIN },
        body,
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      return err({ type: 'auth_failed', message: msg });
    }
    if (!res.ok) {
      // Without the codes a dead refresh token reads as a bare 400, and the
      // callers that fall back to "run login" drop even that.
      const codes = await refusalCodes(res);
      logger.warn('auth.refresh.redeem_failed', { tier, status: res.status, ...codes });
      const detail = [res.status, codes.error, codes.aadsts].filter((part) => part !== undefined).join(', ');
      return err({ type: 'auth_failed', message: `refresh failed (${detail})`, ...refusalCause(codes) });
    }
    const answer = await readTokenAnswer(res);
    if (!answer.ok) return answer;
    const json = answer.value;
    return ok({ accessToken: json.access_token ?? '', expiresIn: json.expires_in ?? 0, refreshToken: json.refresh_token });
  };

  const refreshToken = async (cached: CachedToken): Promise<Result<AccessToken, AuthError>> => {
    const redeemed = await redeemRefreshToken(cached.refresh_token, 'common', SCOPES, 'basic');
    if (!redeemed.ok) return redeemed;
    const validated = accessToken(redeemed.value.accessToken);
    if (!validated.ok) {
      const savedRefresh = await saveRotatedRefreshToken(cached.refresh_token, redeemed.value.refreshToken);
      return savedRefresh.ok ? err({ type: 'auth_failed', message: 'invalid token from refresh' }) : savedRefresh;
    }
    // Merge into the cache as it is NOW, not the snapshot read before the
    // network call: another process may have saved a token meanwhile. Spreading
    // the existing cache keeps the elevated / chatsvcagg / ic3 / guest tokens;
    // elevated carries no refresh token of its own, so wiping it would cost a
    // forced browser re-login.
    const latest = (await readCache()) ?? cached;
    const token: CachedToken = {
      ...latest,
      access_token: validated.value,
      expires_on: Math.floor(Date.now() / 1000) + redeemed.value.expiresIn,
      // An empty one is no refresh token, so `||`: it must not replace the good one.
      refresh_token: redeemed.value.refreshToken || latest.refresh_token,
    };
    const saved = await writeCache(token);
    if (!saved.ok) return saved;
    logger.info('auth.ladder.rung', { rung: 'refresh' });
    return ok(validated.value);
  };

  // Waits its turn, then looks again: a redemption that ran meanwhile may have
  // saved a fresh token, and redeeming again would spend its rotated refresh
  // token for nothing. That token is used unless it is the very one the caller
  // found dead.
  const refreshBasicInTurn = (dead?: string): Promise<Result<AccessToken, AuthError>> =>
    oneRedemptionAtATime(async () =>
      underLock('refresh', async () => {
        const latest = await readCache();
        const saved = accessToken(latest?.access_token ?? '');
        if (saved.ok && saved.value !== dead) {
          logger.info('auth.ladder.rung', { rung: 'cache_after_wait' });
          return ok(saved.value);
        }
        if (!latest?.refresh_token) return err({ type: 'auth_failed', message: 'the cached session ended while this call waited for its turn' });
        return refreshToken(latest);
      })
    );

  // Substrate tokens (chatsvcagg / ic3) carry the SAME Teams appid as the Graph
  // token, so the shared refresh_token redeems for their audiences too — a
  // headless HTTP refresh, no browser. This lets the command path self-heal a
  // lapsed substrate token instead of dead-ending in "run login". The rotated
  // refresh_token is written back to the shared slot (AAD rotates + single-uses
  // it) so the Graph token keeps refreshing from the same RT. The region is not
  // observable here (we never hit the substrate URL) — reuse the last-known
  // region from cache; a mismatch surfaces later as a clean 404, never a wrong
  // read. Callers guard on `cached.refresh_token` being present.
  // Entra takes a refresh token one time and gives a new one with each answer.
  // Every tier saves the new one, into the shared slot of the LATEST cache, also
  // when the access token of the answer is unusable: dropping it leaves a spent
  // refresh token on disk, and the next command dead-ends in a login.
  const saveRotatedRefreshToken = async (previous: string, rotated: string | undefined): Promise<Result<void, AuthError>> => {
    if (!rotated || rotated === previous) return ok(undefined);
    const latest = (await readCache()) ?? { access_token: '', expires_on: 0, refresh_token: '' };
    return writeCache({ ...latest, refresh_token: rotated });
  };

  // The cause of a failure and the code that Entra gave for it, passed on together.
  const causeOf = (error: AuthError): { readonly cause?: AuthFailureCause; readonly aadsts?: string } => {
    if (error.type !== 'auth_failed' || error.cause !== 'session_ended') return {};
    return { cause: error.cause, ...(error.aadsts === undefined ? {} : { aadsts: error.aadsts }) };
  };

  const refreshSubstrateToken = async (
    cached: CachedToken,
    resource: string,
    persist: (token: AccessToken, region: string) => Promise<Result<void, AuthError>>,
    rung: string
  ): Promise<Result<AccessToken, AuthError>> => {
    const redeemed = await redeemRefreshToken(cached.refresh_token, 'common', `${resource}/.default offline_access`, substrateTierOf(resource));
    if (!redeemed.ok && mustReportAsIs(redeemed)) return redeemed;
    if (!redeemed.ok)
      return err({ type: 'auth_failed', message: `${rung}: ${redeemed.error.type === 'auth_failed' ? redeemed.error.message : 'cancelled'}`, ...causeOf(redeemed.error) });
    const savedRefresh = await saveRotatedRefreshToken(cached.refresh_token, redeemed.value.refreshToken);
    if (!savedRefresh.ok) return savedRefresh;
    const raw = redeemed.value.accessToken;
    // Substrate tokens carry a non-Graph audience, so `accessToken()` (the Graph
    // validator) would reject them — accept any well-formed JWT AAD just minted.
    if (!raw.startsWith('eyJ')) return err({ type: 'auth_failed', message: `${rung} returned an unusable token` });
    const substrateToken = accessTokenUnsafe(raw);
    const saved = await persist(substrateToken, cached.chatsvcagg_region ?? DEFAULT_CHATSVCAGG_REGION);
    if (!saved.ok) return saved;
    logger.info('auth.ladder.rung', { rung });
    return ok(substrateToken);
  };

  type SubstrateTier = {
    readonly fresh: (cached: CachedToken | null) => string | undefined;
    readonly resource: string;
    readonly persist: (token: AccessToken, region: string) => Promise<Result<void, AuthError>>;
    readonly rung: string;
  };

  // The same turn-taking for a substrate token. A token saved while this call
  // waited is used, unless it is the very one the caller found dead.
  const refreshSubstrateInTurn = (tier: SubstrateTier, dead: string | undefined): Promise<Result<AccessToken, AuthError>> =>
    oneRedemptionAtATime(async () =>
      underLock('refresh', async () => {
        const latest = await readCache();
        const saved = tier.fresh(latest);
        if (saved !== undefined && saved.startsWith('eyJ') && saved !== dead) return ok(accessTokenUnsafe(saved));
        if (!latest?.refresh_token) return err({ type: 'auth_failed', message: `${tier.rung}: the cached session ended while this call waited for its turn` });
        return refreshSubstrateToken(latest, tier.resource, tier.persist, tier.rung);
      })
    );

  // A forced login promises to refresh all four tokens, but the browser captures the
  // chatsvcagg / ic3 substrate bearers only opportunistically (they fire from Teams
  // traffic that may not occur in the settle window — ic3 needs a chat-history load).
  // Redeem any the dance missed from the freshly-minted refresh token, headlessly —
  // the same path the on-demand getters use, so no second browser is needed.
  // One missed substrate token, redeemed in its turn and under the lock, from
  // the refresh token as it is then (`fresh` only if the cache vanished).
  const redeemMissedTier = async (resource: string, persist: SubstrateTier['persist'], rung: string, fresh: CachedToken | null): Promise<unknown> => {
    if (!holdsRefreshToken(fresh, substrateTierOf(resource))) return undefined;
    return oneRedemptionAtATime(async () => underLock('refresh', async () => refreshSubstrateToken((await readCache()) ?? fresh, resource, persist, rung)));
  };

  const redeemMissedSubstrateAtLogin = async (chatsvcaggCaptured: boolean, ic3Captured: boolean): Promise<void> => {
    if (chatsvcaggCaptured && ic3Captured) return;
    const fresh = await readCache();
    if (!chatsvcaggCaptured) await redeemMissedTier(CHATSVCAGG_RESOURCE, persistChatsvcagg, 'auth.chatsvcagg.login_rt_redeem', fresh);
    if (!ic3Captured) await redeemMissedTier(IC3_RESOURCE, persistIc3, 'auth.ic3.login_rt_redeem', fresh);
  };

  // The fail-fast errors of the three secondary tiers, where no rung is left.
  // `failed` is the redemption that was tried, if one was: when Entra refused it
  // because the sign-in session ended, the error says that.
  type FailFast = (failed?: Result<AccessToken, AuthError>) => Result<never, AuthError>;
  const secondaryUnavailable = (token: string, commands: ReadonlyArray<string>, remedy: string, failed?: Result<AccessToken, AuthError>): Result<never, AuthError> => {
    const endCode = sessionEndCode(failed);
    if (endCode !== undefined) {
      const refused = `the ${token} token (${endCode})`;
      const message = sessionEndedMessage(refused) + neededByNote(commands, 'it');
      return err({ type: 'auth_failed', message, code: SECONDARY_TOKEN_UNAVAILABLE_CODE, cause: 'session_ended' });
    }
    return err({ type: 'auth_failed', message: failFastSecondaryMessage(token, commands, remedy), code: SECONDARY_TOKEN_UNAVAILABLE_CODE });
  };
  const elevatedUnavailable = (): Result<never, AuthError> => secondaryUnavailable('Elevated (M365)', secondaryTokenCommands.elevated, RECAPTURE_ELEVATED_VIA_LOGIN);
  const chatsvcaggUnavailable: FailFast = (failed) => secondaryUnavailable('chatsvcagg (Teams chat)', secondaryTokenCommands.chatsvcagg, RECAPTURE_VIA_LOGIN, failed);
  const ic3Unavailable: FailFast = (failed) => secondaryUnavailable('ic3 (Teams chat history)', secondaryTokenCommands.ic3, RECAPTURE_VIA_LOGIN, failed);
  const notAuthenticated: FailFast = (failed) => {
    const endCode = sessionEndCode(failed);
    if (endCode === undefined) return err({ type: 'auth_failed', message: NOT_AUTHENTICATED_MESSAGE, code: NOT_AUTHENTICATED_CODE });
    const message = sessionEndedMessage(`the basic (Microsoft Graph) token (${endCode})`);
    return err({ type: 'auth_failed', message, code: NOT_AUTHENTICATED_CODE, cause: 'session_ended' });
  };

  // The rungs that need a browser, when this session may open one.
  const browser = deps.browserRungs?.({
    underLock,
    holdRoomToSave,
    persistTeams,
    persistElevated,
    persistChatsvcagg,
    persistIc3,
    redeemMissedSubstrateAtLogin,
    readSignInMarks,
    persistSilentTry,
  });

  // The cache rung, then the refresh rung: the token, or the failed redemption.
  // Undefined when there is nothing to redeem.
  const cachedOrRefreshedBasic = async (): Promise<Result<AccessToken, AuthError> | undefined> => {
    const cached = await readCache();
    const validated = accessToken(cached?.access_token ?? '');
    if (validated.ok) {
      logger.info('auth.ladder.rung', { rung: 'cache' });
      return ok(validated.value);
    }
    if (!holdsRefreshToken(cached, 'basic')) return undefined;
    return refreshBasicInTurn();
  };

  const getAccessToken = async (options?: SignInOptions): Promise<Result<AccessToken, AuthError>> => {
    // `login --force` skips the cache + refresh rungs so a warm session still
    // re-captures every token via the browser (elevated carries no refresh_token,
    // so a cache-hit login would otherwise never refresh it). The full capture
    // of a plain `login` (`renew`) skips them for the same reason.
    const mode = signInMode(options);
    const tried = mode === 'cached' ? await cachedOrRefreshedBasic() : undefined;
    if (tried !== undefined && settles(tried)) return tried;
    // Command path: never launch an interactive browser for the basic token —
    // fail fast with a single-line "run login" error instead of the 5-minute
    // headless-hang poll. The `login` command's manager has this rung.
    const signIn = browser?.signIn;
    if (!signIn) return notAuthenticated(tried);
    // Under --force or renew, the browser layer skips its concurrent-refresh probe
    // so the still-valid cached token cannot short-circuit the full re-capture.
    return signIn(mode);
  };

  // One small public page, asked with no token and no cookie. A page of a hotel
  // network gives another answer.
  const canReachMicrosoft = async (): Promise<boolean> => {
    try {
      const res = await fetchFn(DISCOVERY_URL, { signal: AbortSignal.timeout(REACH_TIMEOUT_MS) });
      const { issuer } = new Object(await res.json()) as Readonly<Record<string, unknown>>;
      return res.ok && typeof issuer === 'string' && issuer.startsWith(`${MICROSOFT_SIGN_IN}/`);
    } catch {
      return false;
    }
  };

  const signInSilently = browser?.signInSilently;
  const keepAlive: KeepAlive | undefined =
    signInSilently === undefined
      ? undefined
      : {
          refreshBasic: async () => {
            const tried = await cachedOrRefreshedBasic();
            if (tried === undefined || wasRefused(tried)) return notAuthenticated(tried);
            return settles(tried) ? tried : err(NO_ANSWER);
          },
          lastFailedTry: async () => {
            const { lastTry } = await readSignInMarks();
            return lastTry;
          },
          signInSilently,
          canReachMicrosoft,
        };

  const ELEVATED_BUFFER_SECONDS = 300;

  // Decode-only, as the readers below: `login` asks it, and it never shows the token.
  const hasRefreshToken = async (): Promise<boolean> => Boolean((await readCache())?.refresh_token);

  const freshGuestToken = (cached: CachedToken | null, tenant: TenantId): string | undefined => {
    const slot = cached?.guest_tokens;
    // `Object.hasOwn`, never `in` — the key is a tenant GUID from outside this
    // process and `in` would match inherited prototype keys.
    if (!slot || !Object.hasOwn(slot, tenant)) return undefined;
    const entry = slot[tenant];
    if (!entry?.access_token || !entry.expires_on) return undefined;
    if (Date.now() / 1000 >= entry.expires_on - ELEVATED_BUFFER_SECONDS) return undefined;
    return entry.access_token;
  };

  /**
   * A Graph token issued by a PARTNER tenant's authority, for a user who is a
   * guest there. Cache -> headless redemption of the shared refresh token; never
   * a browser (the RT already proves the identity; the partner tenant only has to
   * agree the user is a guest).
   *
   * Live-probed 2026-07-16: the guest token reads the partner tenant's whole
   * `/drives` surface (metadata 200, `/content` 302, `?format=pdf` 302), not just
   * `/shares` — which is why the drive-item family takes `--tenant-id` rather
   * than this shipping as a one-shot share-URL download command.
   */
  const noGuestCredentials = (tenant: TenantId): Result<AccessToken, AuthError> =>
    err({
      type: 'auth_failed',
      message: `no cached credentials to obtain a guest token for tenant ${tenant} — run \`{auth-bin} login\``,
      code: SECONDARY_TOKEN_UNAVAILABLE_CODE,
    });

  // `Object.hasOwn`, as for a guest token: the host comes from the caller.
  const freshSharePointToken = (cached: CachedToken | null, host: SharePointHost): string | undefined => {
    const slot = cached?.sharepoint_tokens;
    if (!slot || !Object.hasOwn(slot, host)) return undefined;
    const entry = slot[host];
    if (!entry?.access_token || !entry.expires_on) return undefined;
    if (Date.now() / 1000 >= entry.expires_on - ELEVATED_BUFFER_SECONDS) return undefined;
    return entry.access_token;
  };

  // The status report of each cached SharePoint host, sorted by host. A key that
  // is not a SharePoint host (a hand-edited cache) is not reported, so the report
  // carries no free text. The reason of an unavailable host is status's own text.
  const isCachedHost = (key: string): boolean => {
    const parsed = parseSharePointHost(key);
    return parsed.ok && parsed.value === key;
  };

  const sharePointHostInfo = (entry: { access_token: string; expires_on: number } | undefined, refresh: TokenTierInfo['refresh']): TokenTierInfo => {
    const expiresInSeconds = typeof entry?.expires_on === 'number' ? Math.floor(entry.expires_on - Date.now() / 1000) : undefined;
    const available = Boolean(entry?.access_token) && (expiresInSeconds ?? 0) > ELEVATED_BUFFER_SECONDS;
    return { available, expiresInSeconds, scopes: decodeScopes(entry?.access_token), refresh };
  };

  const sharePointReport = (cached: CachedToken | null, refresh: TokenTierInfo['refresh']): Pick<TokenInfo, 'sharepoint'> => {
    const slot = cached?.sharepoint_tokens ?? {};
    const hosts = Object.keys(slot)
      .filter(isCachedHost)
      .toSorted((a, b) => (a < b ? -1 : 1));
    if (hosts.length === 0) return {};
    return { sharepoint: Object.fromEntries(hosts.map((host) => [host, sharePointHostInfo(slot[host], refresh)])) };
  };

  const noSharePointCredentials = (): Result<never, AuthError> =>
    err({
      type: 'auth_failed',
      message: 'No SharePoint token: the token cache holds no refresh token to redeem for one. Run `{auth-bin} login` in a terminal to sign in, then ask again.',
      code: SECONDARY_TOKEN_UNAVAILABLE_CODE,
    });

  // The status and the codes of the refusal, as the redemption names them. A
  // refresh token past the end of its sign-in session is said as such.
  const sharePointRefusal = (error: AuthError): Result<never, AuthError> => {
    if (isReportedAsIs(error)) return err(error);
    const detail = error.type === 'auth_failed' ? error.message : 'cancelled';
    if (error.type === 'auth_failed' && error.cause === 'session_ended') {
      return err({ type: 'auth_failed', message: sessionEndedMessage(`the SharePoint token (${detail})`), code: SECONDARY_TOKEN_UNAVAILABLE_CODE, cause: 'session_ended' });
    }
    return err({
      type: 'auth_failed',
      message: `No SharePoint token for this host (${detail}): the host may belong to another tenant, or its administrator may not allow this client.`,
      code: SECONDARY_TOKEN_UNAVAILABLE_CODE,
    });
  };

  // A token for one SharePoint host: the cache, then a redemption of the shared
  // refresh token for that host. Never a browser. The events name the tier, not
  // the host.
  const getSharePointAccessToken = async (host: SharePointHost): Promise<Result<AccessToken, AuthError>> => {
    const fresh = freshSharePointToken(await readCache(), host);
    if (fresh !== undefined) {
      logger.info('auth.sharepoint.cache_hit');
      return ok(accessTokenUnsafe(fresh));
    }
    return oneRedemptionAtATime(async () => underLock('refresh', async () => redeemSharePointToken(host)));
  };

  // Runs in its turn, so it reads the cache again: a token for the host saved
  // while it waited is the one to use, unless it is the one the caller found dead.
  const redeemSharePointToken = async (host: SharePointHost, dead?: string): Promise<Result<AccessToken, AuthError>> => {
    const current = await readCache();
    const savedMeanwhile = freshSharePointToken(current, host);
    if (savedMeanwhile !== undefined && savedMeanwhile !== dead) return ok(accessTokenUnsafe(savedMeanwhile));
    if (!holdsRefreshToken(current, 'sharepoint')) return noSharePointCredentials();
    const redeemed = await redeemRefreshToken(current.refresh_token, 'common', `https://${host}/.default offline_access`, 'sharepoint');
    if (!redeemed.ok) return sharePointRefusal(redeemed.error);
    return keepSharePointToken(host, current.refresh_token, redeemed.value);
  };

  // The rotated refresh token goes into the shared slot first, as for the other
  // tiers, and is kept also when the answer token is not: Entra single-uses the
  // refresh token, so dropping the rotated one would end the session at the next
  // command. Then the token entry is merged into the cache as it is NOW: the
  // redemption awaited the network, and another tier may have saved a token
  // meanwhile (the 2026-07-15 clobber).
  type Redeemed = { readonly accessToken: string; readonly expiresIn: number; readonly refreshToken: string | undefined };
  const keepSharePointToken = async (host: SharePointHost, previous: string, redeemed: Redeemed): Promise<Result<AccessToken, AuthError>> => {
    const savedRefresh = await saveRotatedRefreshToken(previous, redeemed.refreshToken);
    if (!savedRefresh.ok) return savedRefresh;
    const audience = audienceClass(decodeJwtPayload(redeemed.accessToken)['aud'], host);
    if (!ACCEPTED_AUDIENCES.includes(audience)) {
      const message = `The SharePoint redemption returned an unusable token (audience class ${audience}), so it was not kept.`;
      return err({ type: 'auth_failed', message, code: SECONDARY_TOKEN_UNAVAILABLE_CODE });
    }
    const latest = (await readCache()) ?? { access_token: '', expires_on: 0, refresh_token: '' };
    const entry = { access_token: redeemed.accessToken, expires_on: Math.floor(Date.now() / 1000) + redeemed.expiresIn };
    const saved = await writeCache({ ...latest, sharepoint_tokens: { ...latest.sharepoint_tokens, [host]: entry } });
    if (!saved.ok) return saved;
    logger.info('auth.ladder.rung', { rung: 'sharepoint' });
    return ok(accessTokenUnsafe(redeemed.accessToken));
  };

  const getGuestAccessToken = async (tenant: TenantId): Promise<Result<AccessToken, AuthError>> => {
    const cached = await readCache();
    const fresh = freshGuestToken(cached, tenant);
    if (fresh !== undefined) {
      logger.info('auth.guest.cache_hit', { tenant });
      return ok(accessTokenUnsafe(fresh));
    }
    if (!holdsRefreshToken(cached, 'guest')) return noGuestCredentials(tenant);
    return oneRedemptionAtATime(async () => underLock('refresh', async () => redeemGuestToken(tenant)));
  };

  // Runs in its turn, so it reads the cache again: a guest token or a rotated
  // refresh token saved while it waited is the one to use, unless it is the one
  // the caller found dead.
  // Naming the tenant matters: the caller passed a `--tenant-id` (or resolved
  // one from a sharing URL) and needs to know WHICH tenant refused, not that
  // "a refresh failed". A partner tenant refuses when the user is not a guest
  // there, or when the Teams client is not consented in it (AADSTS65001).
  const guestRefusal = (tenant: TenantId, error: AuthError): Result<never, AuthError> => {
    if (isReportedAsIs(error)) return err(error);
    const detail = error.type === 'auth_failed' ? error.message : 'cancelled';
    if (error.type === 'auth_failed' && error.cause === 'session_ended') {
      return err({
        type: 'auth_failed',
        message: sessionEndedMessage(`a guest token (${detail})`),
        code: SECONDARY_TOKEN_UNAVAILABLE_CODE,
        cause: 'session_ended',
      });
    }
    return err({
      type: 'auth_failed',
      message: `tenant ${tenant} refused a guest token (${detail}) — you may not be a guest in that tenant, or its administrator has not consented to this client`,
      code: SECONDARY_TOKEN_UNAVAILABLE_CODE,
    });
  };

  const redeemGuestToken = async (tenant: TenantId, dead?: string): Promise<Result<AccessToken, AuthError>> => {
    const current = await readCache();
    const savedMeanwhile = freshGuestToken(current, tenant);
    if (savedMeanwhile !== undefined && savedMeanwhile !== dead) return ok(accessTokenUnsafe(savedMeanwhile));
    if (!current?.refresh_token) return noGuestCredentials(tenant);
    const redeemed = await redeemRefreshToken(current.refresh_token, tenant, SCOPES, 'guest');
    if (!redeemed.ok) return guestRefusal(tenant, redeemed.error);
    const savedRefresh = await saveRotatedRefreshToken(current.refresh_token, redeemed.value.refreshToken);
    if (!savedRefresh.ok) return savedRefresh;
    const validated = accessToken(redeemed.value.accessToken);
    if (!validated.ok) return err({ type: 'auth_failed', message: `tenant ${tenant} returned an unusable guest token` });

    // Re-read before writing: this function awaited a network call, so the cache
    // on disk may have moved under us (another tier's refresh). Merge into the
    // LATEST, never into the `cached` snapshot taken before the await — that is
    // the 2026-07-15 clobber, which silently dropped sibling tokens.
    const latest = (await readCache()) ?? { access_token: '', expires_on: 0, refresh_token: '' };
    const saved = await writeCache({
      ...latest,
      guest_tokens: { ...latest.guest_tokens, [tenant]: { access_token: validated.value, expires_on: Math.floor(Date.now() / 1000) + redeemed.value.expiresIn } },
    });
    if (!saved.ok) return saved;
    logger.info('auth.ladder.rung', { rung: 'guest', tenant });
    return ok(validated.value);
  };

  /**
   * Narrowing helper: returns the cached elevated token if it exists,
   * has an expiry, and is at least 5 minutes from expiring; otherwise
   * undefined. Returning the token directly (instead of a boolean)
   * lets callers skip a redundant `cached?.elevated_access_token`
   * second-check after `isElevatedFresh` returns truthy.
   */
  const freshElevatedToken = (cached: CachedToken | null): string | undefined => {
    if (!cached?.elevated_access_token || !cached.elevated_expires_on) return undefined;
    if (Date.now() / 1000 >= cached.elevated_expires_on - ELEVATED_BUFFER_SECONDS) return undefined;
    return cached.elevated_access_token;
  };

  // Decode-only preflight: does the persisted cache hold an elevated token the
  // historical-version commands could use right now? Reuses `freshElevatedToken`
  // (same 300s buffer the download path applies), so `available` never disagrees
  // with what `getElevatedAccessToken` would decide — but it never captures or
  // refreshes. `expiresInSeconds` is the raw exp − now (negative once past), so a
  // caller sees the runway even when the token is inside the buffer.
  const getCachedBasicToken = async (): Promise<AccessToken | undefined> => {
    const cached = await readCache();
    const token = cached?.access_token;
    return token === undefined || token === '' ? undefined : accessTokenUnsafe(token);
  };

  const getCachedElevatedInfo = async (): Promise<CachedTierInfo> => {
    const cached = await readCache();
    const exp = cached?.elevated_expires_on;
    const expiresInSeconds = typeof exp === 'number' ? Math.floor(exp - Date.now() / 1000) : undefined;
    return { available: freshElevatedToken(cached) !== undefined, expiresInSeconds, scopes: decodeScopes(cached?.elevated_access_token) };
  };

  const getElevatedAccessToken = async (options?: { readonly awaitSignIn?: boolean }): Promise<Result<AccessToken, AuthError>> => {
    const fresh = freshElevatedToken(await readCache());
    const validated = fresh !== undefined ? accessToken(fresh) : null;
    if (validated?.ok) {
      logger.info('auth.elevated.cache_hit');
      return ok(validated.value);
    }
    // Elevated absent, expired, or malformed; need to re-capture.
    const recapture = browser?.recaptureElevated;
    if (!recapture) return elevatedUnavailable();
    // Normally the persistent profile cookies do the silent SSO with no UI
    // prompt. When they have lapsed the tenant serves a sign-in form instead,
    // and `awaitSignIn` decides whether we wait for it to be filled in.
    return recapture(options);
  };

  // chatsvcagg shares the elevated expiry buffer. The token itself carries no
  // refresh_token, but it shares the Teams appid with the Graph token — so the
  // shared RT redeems for it (see `refreshSubstrateToken`); browser re-capture
  // is the fallback when that RT is absent or rejected.
  const freshChatsvcaggToken = (cached: CachedToken | null): string | undefined => {
    if (!cached?.chatsvcagg_access_token || !cached.chatsvcagg_expires_on) return undefined;
    if (Date.now() / 1000 >= cached.chatsvcagg_expires_on - ELEVATED_BUFFER_SECONDS) return undefined;
    return cached.chatsvcagg_access_token;
  };
  const chatsvcaggTier: SubstrateTier = { fresh: freshChatsvcaggToken, resource: CHATSVCAGG_RESOURCE, persist: persistChatsvcagg, rung: 'auth.chatsvcagg.refresh' };

  // Decode-only preflight (mirrors getCachedElevatedInfo) so login's four-token
  // status reports the chatsvcagg substrate token without capturing or refreshing.
  const getCachedChatsvcaggInfo = async (): Promise<CachedTierInfo> => {
    const cached = await readCache();
    const exp = cached?.chatsvcagg_expires_on;
    const expiresInSeconds = typeof exp === 'number' ? Math.floor(exp - Date.now() / 1000) : undefined;
    return { available: freshChatsvcaggToken(cached) !== undefined, expiresInSeconds, scopes: decodeScopes(cached?.chatsvcagg_access_token) };
  };

  // `ignoreCache` is how a caller says the cached token is DEAD rather than
  // stale. A substrate token can be revoked server-side while still inside its
  // expiry window (a second sign-in invalidates the previous session's), and
  // nothing in the cache records that — so the freshness check happily returns
  // a token the service will 401. The substrate request path sets this after a
  // 401 to force a redemption from the shared refresh token. Observed live
  // 2026-08-31: a token minted at 07:18 was rejected at 13:47 with hours of
  // stated life left, while a freshly redeemed one worked instantly.
  // The headless rung of a substrate token: a redemption from the shared refresh
  // token, past the dead token when the caller found one. Undefined when there
  // is nothing to redeem. A result that does not settle the call sends it to
  // the browser rung, or to the fail-fast, which names its cause.
  const redeemSubstrate = async (tier: SubstrateTier, cached: CachedToken | null, dead: string | undefined): Promise<Result<AccessToken, AuthError> | undefined> => {
    if (!holdsRefreshToken(cached, substrateTierOf(tier.resource))) return undefined;
    return refreshSubstrateInTurn(tier, dead);
  };

  // A redemption that settles the call ends it. Else the browser rung is next,
  // when this session has one, and else the fail-fast of the tier.
  const afterRedemption = async (
    redeemed: Result<AccessToken, AuthError> | undefined,
    recapture: (() => Promise<Result<AccessToken, AuthError>>) | undefined,
    failFast: FailFast
  ): Promise<Result<AccessToken, AuthError>> => {
    if (redeemed !== undefined && settles(redeemed)) return redeemed;
    if (!recapture) return failFast(redeemed);
    return recapture();
  };

  const getChatsvcaggAccessToken = async (options?: { readonly ignoreCache?: boolean }): Promise<Result<AccessToken, AuthError>> => {
    // chatsvcagg tokens carry `aud=https://chatsvcagg.teams.microsoft.com`,
    // not Graph — the `accessToken()` validator's `isGraphToken` check
    // would reject every cached chatsvcagg token and force a recapture on
    // every call. `freshChatsvcaggToken` already validates expiry from the
    // JWT payload, which is the only thing we need at this boundary.
    const cached = await readCache();
    const ignoreCache = options?.ignoreCache === true;
    const fresh = ignoreCache ? undefined : freshChatsvcaggToken(cached);
    if (fresh !== undefined && fresh.startsWith('eyJ')) {
      logger.info('auth.chatsvcagg.cache_hit');
      return ok(accessTokenUnsafe(fresh));
    }
    // Headless FIRST, on every manager. The shared RT mints this audience over
    // HTTP, so a browser is never the cheaper route; when this sat inside the
    // fail-fast branch below, a manager that was ALLOWED a browser skipped the
    // refresh entirely and opened a window for a token an HTTP call could mint.
    const redeemed = await redeemSubstrate(chatsvcaggTier, cached, ignoreCache ? cached?.chatsvcagg_access_token : undefined);
    return afterRedemption(redeemed, browser?.recaptureChatsvcagg, chatsvcaggUnavailable);
  };

  const getChatsvcaggRegion = async (): Promise<string> => {
    // Region MUST be paired with a live chatsvcagg bearer — the substrate
    // routes per region, and a mismatched region produces an immediate 404.
    // Trigger the token path first so a freshly-captured region lands in
    // cache before we read it (no-op when the cached token is still warm).
    await getChatsvcaggAccessToken();
    const cached = await readCache();
    return cached?.chatsvcagg_region ?? DEFAULT_CHATSVCAGG_REGION;
  };

  // IC3 shares the same expiry buffer / recovery shape as chatsvcagg: the token
  // has no refresh_token of its own but rides the shared Teams RT for a headless
  // refresh, with browser re-capture as the fallback. Region is reused from the
  // chatsvcagg slot.
  const freshIc3Token = (cached: CachedToken | null): string | undefined => {
    if (!cached?.ic3_access_token || !cached.ic3_expires_on) return undefined;
    if (Date.now() / 1000 >= cached.ic3_expires_on - ELEVATED_BUFFER_SECONDS) return undefined;
    return cached.ic3_access_token;
  };
  const ic3Tier: SubstrateTier = { fresh: freshIc3Token, resource: IC3_RESOURCE, persist: persistIc3, rung: 'auth.ic3.refresh' };

  // Decode-only preflight (mirrors getCachedElevatedInfo) for the ic3 substrate token.
  const getCachedIc3Info = async (): Promise<CachedTierInfo> => {
    const cached = await readCache();
    const exp = cached?.ic3_expires_on;
    const expiresInSeconds = typeof exp === 'number' ? Math.floor(exp - Date.now() / 1000) : undefined;
    return { available: freshIc3Token(cached) !== undefined, expiresInSeconds, scopes: decodeScopes(cached?.ic3_access_token) };
  };

  // Decode-only: the end of the sign-in session that the cache predicts.
  const getSessionEnd = async (): Promise<SessionEnd | undefined> => {
    const signedInAt = (await readCache())?.signed_in_at;
    if (typeof signedInAt !== 'number') return undefined;
    const endsAt = signedInAt + SIGN_IN_SESSION_SECONDS;
    return { endsAt: new Date(endsAt * 1000).toISOString(), endsInSeconds: Math.floor(endsAt - Date.now() / 1000) };
  };

  // Decode-only, like the readers above. The elevated token has no refresh token
  // of its own, so its refresh is `interactive`. The two substrate tokens heal
  // from the shared refresh token, so their refresh is `automatic`, but only
  // while the cache holds one and the sign-in session did not end: else only a
  // sign-in renews them.
  const getTokenInfo = async (): Promise<Result<TokenInfo, TokenReportError>> => {
    const basic = await getCachedBasicToken();
    if (basic === undefined) return err({ type: 'auth_failed', message: NO_CACHED_SESSION_MESSAGE, code: NOT_AUTHENTICATED_CODE });
    const claims = decodeJwtPayload(basic);
    const aud = claims['aud'];
    const exp = claims['exp'];
    const refreshTokenCached = await hasRefreshToken();
    const session = await getSessionEnd();
    const route = substrateRoute(refreshTokenCached, session);
    return ok({
      scopes: decodeScopes(basic),
      audience: typeof aud === 'string' ? aud : undefined,
      expiresAt: typeof exp === 'number' ? new Date(exp * 1000).toISOString() : undefined,
      expiresInSeconds: typeof exp === 'number' ? Math.floor(exp - Date.now() / 1000) : undefined,
      refreshTokenCached,
      ...(session === undefined ? {} : { session }),
      elevated: buildTier(await getCachedElevatedInfo(), ELEVATED_ROUTE),
      chatsvcagg: buildTier(await getCachedChatsvcaggInfo(), route),
      ic3: buildTier(await getCachedIc3Info(), route),
      ...sharePointReport(await readCache(), route.refresh),
    });
  };

  /** `ignoreCache` as on `getChatsvcaggAccessToken`: the cached token is dead, not stale. */
  const getIc3AccessToken = async (options?: { readonly ignoreCache?: boolean }): Promise<Result<AccessToken, AuthError>> => {
    // IC3 tokens carry `aud=https://ic3.teams.office.com`, not Graph — the
    // `accessToken()` validator's `isGraphToken` check would reject every
    // cached IC3 token and force a recapture on every call. `freshIc3Token`
    // validates expiry from the JWT payload, which is the only thing we
    // need at this boundary.
    const cached = await readCache();
    const ignoreCache = options?.ignoreCache === true;
    const fresh = ignoreCache ? undefined : freshIc3Token(cached);
    if (fresh !== undefined && fresh.startsWith('eyJ')) {
      logger.info('auth.ic3.cache_hit');
      return ok(accessTokenUnsafe(fresh));
    }
    // Headless first, same reasoning as chatsvcagg above.
    const redeemed = await redeemSubstrate(ic3Tier, cached, ignoreCache ? cached?.ic3_access_token : undefined);
    return afterRedemption(redeemed, browser?.recaptureIc3, ic3Unavailable);
  };

  // A replay: a service refused the token whose fingerprint the caller sends
  // back. The cache's token is the answer when it is another one (a newer token
  // saved since); otherwise the refresh token is redeemed past the refused one,
  // in turn and under the lock, so a replay that waited uses the token the one
  // before it saved. No replay reaches a browser.
  const notRefused = async (token: string, refused: TokenFingerprint): Promise<boolean> => (await tokenFingerprint(token)) !== refused;
  // The redemption's own failure is reported when it must be; any other is the
  // tier's fail-fast, which names the end of the session when that was the cause.
  const orFailFast = (redeemed: Result<AccessToken, AuthError>, failFast: FailFast): Result<AccessToken, AuthError> => (settles(redeemed) ? redeemed : failFast(redeemed));

  const replayBasic = async (refused: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    const cached = await readCache();
    const current = accessToken(cached?.access_token ?? '');
    if (current.ok && (await notRefused(current.value, refused))) return ok(current.value);
    if (!holdsRefreshToken(cached, 'basic')) return notAuthenticated();
    return orFailFast(await refreshBasicInTurn(cached.access_token), notAuthenticated);
  };

  // Elevated carries no refresh token: past the refused one only a browser
  // renews it.
  const replayElevated = async (refused: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    const current = accessToken(freshElevatedToken(await readCache()) ?? '');
    if (current.ok && (await notRefused(current.value, refused))) return ok(current.value);
    return elevatedUnavailable();
  };

  const replaySubstrate = async (tier: SubstrateTier, failFast: FailFast, refused: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    const cached = await readCache();
    const current = tier.fresh(cached);
    if (current?.startsWith('eyJ') === true && (await notRefused(current, refused))) return ok(accessTokenUnsafe(current));
    if (!holdsRefreshToken(cached, substrateTierOf(tier.resource))) return failFast();
    return orFailFast(await refreshSubstrateInTurn(tier, current), failFast);
  };

  const replayGuest = async (tenant: TenantId, refused: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    const cached = await readCache();
    const current = freshGuestToken(cached, tenant);
    if (current !== undefined && (await notRefused(current, refused))) return ok(accessTokenUnsafe(current));
    if (!holdsRefreshToken(cached, 'guest')) return noGuestCredentials(tenant);
    return oneRedemptionAtATime(async () => underLock('refresh', async () => redeemGuestToken(tenant, current)));
  };

  const replaySharePoint = async (host: SharePointHost, refused: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    const current = freshSharePointToken(await readCache(), host);
    if (current !== undefined && (await notRefused(current, refused))) return ok(accessTokenUnsafe(current));
    return oneRedemptionAtATime(async () => underLock('refresh', async () => redeemSharePointToken(host, current)));
  };

  const replay = (request: TokenRequest, refused: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    if (request.tier === 'guest') return replayGuest(request.tenant, refused);
    if (request.tier === 'sharepoint') return replaySharePoint(request.host, refused);
    if (request.tier === 'chatsvcagg') return replaySubstrate(chatsvcaggTier, chatsvcaggUnavailable, refused);
    if (request.tier === 'ic3') return replaySubstrate(ic3Tier, ic3Unavailable, refused);
    if (request.tier === 'elevated') return replayElevated(refused);
    return replayBasic(refused);
  };

  // A plain request climbs the ladder as a command would, with the browser
  // rungs this ladder was built with. Where a browser may open, a person is at
  // the terminal, so the elevated recapture waits for their sign-in.
  const issueToken = (request: TokenRequest, rejected?: TokenFingerprint): Promise<Result<AccessToken, AuthError>> => {
    if (rejected !== undefined) return replay(request, rejected);
    if (request.tier === 'guest') return getGuestAccessToken(request.tenant);
    if (request.tier === 'sharepoint') return getSharePointAccessToken(request.host);
    if (request.tier === 'chatsvcagg') return getChatsvcaggAccessToken();
    if (request.tier === 'ic3') return getIc3AccessToken();
    if (request.tier === 'elevated') return getElevatedAccessToken({ awaitSignIn: true });
    return getAccessToken();
  };

  // The region as the cache holds it: no token is fetched to refresh it. The
  // default stands in only for a cache that names none; a cache gone since the
  // token was issued, or unreadable, gives no region.
  const cachedRegion = async (): Promise<Result<string, AuthError>> => {
    const cached = await fs.readJson<Partial<CachedToken> | null>(cachePath);
    if (!cached.ok || cached.value === null) return err({ type: 'auth_failed', message: REGION_UNREADABLE_MESSAGE, code: SECONDARY_TOKEN_UNAVAILABLE_CODE });
    return ok(cached.value.chatsvcagg_region ?? DEFAULT_CHATSVCAGG_REGION);
  };

  // Signing out holds the lock too, so the profile is never wiped under a
  // sign-in another process is running.
  const logout = async (): Promise<Result<void, AuthError>> => underLock('logout', async () => logoutHoldingLock());
  const logoutHoldingLock = async (): Promise<Result<void, AuthError>> => {
    try {
      await fs.deleteIfExists(cachePath);
      // A process killed during a save can leave a temp file with tokens in it.
      await fs.deleteLeftTemps(cachePath);
      // Wipe the Playwright persistent browser profile too. Previously
      // `logout` only cleared the token cache, leaving stale auth cookies
      // behind — so the documented remediation
      // `ask-marcel-office logout && ask-marcel-office login` would reuse
      // the same expired cookies on the next elevated-capture attempt
      // and fail again. The profile contains only auth-flow state;
      // wiping it forces silent SSO to re-authenticate against
      // m365.cloud.microsoft on the next login. Both ops are
      // best-effort: `deleteDirIfExists` already returns ok when the
      // directory does not exist.
      await fs.deleteDirIfExists(browserProfileDir);
      await browser?.close();
      return ok(undefined);
    } catch (e) {
      await fs.deleteIfExists(cachePath);
      await fs.deleteDirIfExists(browserProfileDir);
      return err({ type: 'auth_failed', message: e instanceof Error ? e.message : String(e) });
    }
  };

  // `redeemMissedSubstrateAtLogin` only ever ran INSIDE the browser dance, so a
  // plain `login` on a warm cache never reached it. Same redemption, callable on
  // its own and keyed on what is actually stale.
  const warmSubstrateTokens = async (): Promise<void> => {
    const cached = await readCache();
    await redeemMissedSubstrateAtLogin(freshChatsvcaggToken(cached) !== undefined, freshIc3Token(cached) !== undefined);
  };

  const getLastElevatedOutcome = (): ElevatedOutcome | null => browser?.lastElevatedOutcome() ?? null;
  const getLastChatsvcaggOutcome = (): ElevatedOutcome | null => browser?.lastChatsvcaggOutcome() ?? null;

  return {
    getAccessToken,
    getElevatedAccessToken,
    getGuestAccessToken,
    getChatsvcaggAccessToken,
    getChatsvcaggRegion,
    getIc3AccessToken,
    warmSubstrateTokens,
    logout,
    getLastElevatedOutcome,
    getLastChatsvcaggOutcome,
    getCachedBasicToken,
    hasRefreshToken,
    getCachedElevatedInfo,
    getCachedChatsvcaggInfo,
    getCachedIc3Info,
    getSessionEnd,
    getTokenInfo,
    ...(keepAlive === undefined ? {} : { keepAlive }),
    issueToken,
    cachedRegion,
  };
};

export { createAuthLadder, neededByNote, NO_SECONDARY_TOKEN_COMMANDS, NO_TRY };
export type {
  AuthError,
  AuthLadder,
  AuthManager,
  BrowserRungs,
  CachedTierInfo,
  ElevatedOutcome,
  FetchFn,
  LoginAuthFactory,
  SecondaryTokenCommands,
  SessionEnd,
  SignInMarks,
  SignInMode,
  SilentOutcome,
  TokenCacheAccess,
  TokenLadder,
};

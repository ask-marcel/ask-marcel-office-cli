import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';

// `session_ended`: Entra refused the refresh token because the sign-in session
// ended (AADSTS700084, about 24 hours after the browser sign-in, or AADSTS70043,
// a sign-in frequency policy of the tenant). The code stays the one of the tier;
// the cause tells the caller why, and `aadsts` is the code that Entra gave.
// `refused`: Entra refused the refresh token for another reason. A failure with no
// cause says nothing about the session: no network, or a service that is down.
// `doubtful_page`: a silent sign-in ended on a page that is not of Microsoft, so
// it is only likely that a person is needed.
type AuthFailureCause = 'session_ended' | 'refused' | 'doubtful_page';

// Why Microsoft gave no token for the refresh token. `refused`: Entra said no, and
// `aadsts` is its code. `no_answer`: no usable answer came (no network, a service
// that is down or busy, a page of another network), so a later try can pass.
type RenewalFailure = { readonly reason: 'refused' | 'no_answer'; readonly aadsts?: string };

type AuthError = { type: 'auth_failed'; message: string; code?: string; cause?: AuthFailureCause; aadsts?: string; renewal?: RenewalFailure } | { type: 'auth_cancelled' };

// The code of a browser that did not start in its time limit. The sign-in is
// not in doubt, so `login` stops there and keeps the browser cookies.
const BROWSER_LAUNCH_TIMEOUT_CODE = 'browser_launch_timeout';

// No browser could start, and ours is not installed or lacks system libraries. Only
// the person can change that, and the sign-in is not in doubt, so `login` stops there too.
const BROWSER_MISSING_CODE = 'browser_missing';

// The codes of a silent sign-in (`login --keep-alive`) that gave no new session.
// A person is needed: Microsoft or the organization asks for the password or the
// second factor. Not renewed: this try failed for another reason, a later one can pass.
const SIGN_IN_NEEDS_PERSON_CODE = 'sign_in_needs_person';
const SIGN_IN_NOT_RENEWED_CODE = 'sign_in_not_renewed';

// Its code is `sign_in_needs_person`: the first sign-in, or the one after a logout.
const NOBODY_SIGNED_IN_MESSAGE = 'Nobody is signed in on this computer, and the first sign-in needs a person. Run `{auth-bin} login` in a terminal.';

// Decode-only preflight info for one token tier: availability, remaining runway,
// and the scopes granted to that token (decoded from its `scp` claim; empty when
// the token or the claim is absent).
type CachedTierInfo = { readonly available: boolean; readonly expiresInSeconds: number | undefined; readonly scopes: ReadonlyArray<string> };

// The predicted end of the sign-in session: Entra stops the refresh token about
// 24 hours after the browser sign-in that gave it. `endsInSeconds` is negative
// after the end. It is a prediction only: it never stops a redemption.
type SessionEnd = { readonly endsAt: string; readonly endsInSeconds: number };

// The last silent sign-in that gave no new session, and how many failed in a row.
// A new session removes it.
// `started`: its window is still open, or its process was killed. `doubtful`: the
// first page that asked for a person was not of Microsoft.
type SilentTry = { readonly secondsAgo: number; readonly needsPerson: boolean; readonly failures: number; readonly started: boolean; readonly doubtful: boolean };

// What a silent sign-in needs when its turn comes. `judged`: the session that was
// too close to its end, so another end means that another process renewed it.
// `pauseAfter` gives the error of a pause, or undefined when a window may open.
type SilentRequest = {
  readonly judged: SessionEnd | undefined;
  readonly pauseAfter: (last: SilentTry | undefined) => Result<never, AuthError> | undefined;
};

/** What `login --keep-alive` needs from the sign-in session, besides its report. */
type KeepAlive = {
  // The cached basic token, or a new one from the refresh token. Never a browser.
  // Its code is `sign_in_not_renewed` when Entra gave no answer: the session can be good.
  readonly refreshBasic: () => Promise<Result<AccessToken, AuthError>>;
  readonly lastFailedTry: () => Promise<SilentTry | undefined>;
  // One short browser capture with the cookies kept, that waits for no person.
  readonly signInSilently: (request: SilentRequest) => Promise<Result<void, AuthError>>;
  // False with no network, or when a page of another network answers.
  readonly canReachMicrosoft: () => Promise<boolean>;
};

/**
 * What `login` and `logout` need from the sign-in session (ADR 0004). The
 * AuthManager (src/infra/auth.ts) supplies it, with every other tier besides.
 */
type AuthSession = {
  // `force`: `login --force`, the capture that clears the browser cookies.
  // `renew`: the full capture of every tier and the refresh token, with the cookies kept.
  readonly getAccessToken: (options?: { readonly force?: boolean; readonly renew?: boolean }) => Promise<Result<AccessToken, AuthError>>;
  readonly getElevatedAccessToken: (options?: { readonly awaitSignIn?: boolean }) => Promise<Result<AccessToken, AuthError>>;
  readonly warmSubstrateTokens?: () => Promise<void>;
  readonly getCachedElevatedInfo?: () => Promise<CachedTierInfo>;
  // Decode-only reads that tell `login` if the session can renew itself. A
  // manager with no token cache omits them, and `login` then leaves it alone.
  readonly hasRefreshToken?: () => Promise<boolean>;
  readonly getCachedChatsvcaggInfo?: () => Promise<CachedTierInfo>;
  readonly getCachedIc3Info?: () => Promise<CachedTierInfo>;
  // Decode-only: the end of the sign-in session, or undefined when the cache
  // does not hold the time of the browser sign-in.
  readonly getSessionEnd?: () => Promise<SessionEnd | undefined>;
  readonly logout: () => Promise<Result<void, AuthError>>;
};

export { BROWSER_LAUNCH_TIMEOUT_CODE, BROWSER_MISSING_CODE, NOBODY_SIGNED_IN_MESSAGE, SIGN_IN_NEEDS_PERSON_CODE, SIGN_IN_NOT_RENEWED_CODE };
export type { AuthError, AuthFailureCause, AuthSession, CachedTierInfo, KeepAlive, RenewalFailure, SessionEnd, SilentRequest, SilentTry };

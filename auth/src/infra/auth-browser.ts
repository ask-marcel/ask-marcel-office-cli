import { homedir } from 'node:os';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import { accessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { AtomicFileWrites, FileSystem } from '@ask-marcel/office-core/use-cases/ports/filesystem.ts';
import type { Logger } from '@ask-marcel/office-core/use-cases/ports/logger.ts';
import type { AuthError, BrowserRungs, ElevatedOutcome, FetchFn, SecondaryTokenCommands, SignInMarks, SignInMode, SilentOutcome, TokenCacheAccess, TokenLadder } from './auth.ts';
import { createAuthLadder, neededByNote, NO_SECONDARY_TOKEN_COMMANDS } from './auth.ts';
import { resolveAuthPaths } from '@ask-marcel/office-core/infra/auth-paths.ts';
import type { BothTokensResult, BrowserAuth, ChatsvcaggTokenResult, ElevatedFailureReason, Ic3TokenResult, SignInCaptureOptions } from './browser-auth.ts';
import { createBrowserAuth, launchTimeoutMs } from './browser-auth.ts';
import { launchTimeoutMessage, ssoTimeoutMessage } from './browser-capture-texts.ts';
import type { KeepAlive, SilentTry } from '../use-cases/ports/auth-session.ts';
import {
  BROWSER_LAUNCH_TIMEOUT_CODE,
  BROWSER_MISSING_CODE,
  NOBODY_SIGNED_IN_MESSAGE,
  SIGN_IN_NEEDS_PERSON_CODE,
  SIGN_IN_NOT_RENEWED_CODE,
} from '../use-cases/ports/auth-session.ts';
import { createBunFileSystem } from '@ask-marcel/office-core/infra/filesystem-bun.ts';
import { createNodeFileSystem } from '@ask-marcel/office-core/infra/filesystem-node.ts';
import type { TokenCacheLock } from './token-cache-lock.ts';

// The browser half of auth: the rungs of the ladder that drive the Playwright
// sign-in browser (browser-auth.ts), and the factories that build an auth manager
// from the ladder (auth.ts) and those rungs. auth.ts never imports this file, so
// a session that may not open a browser runs on the ladder alone.

// Microsoft moved the Teams web app here; `teams.microsoft.com` now 302s to it.
// Navigating straight to the destination drops a redirect hop from every
// capture, and keeps the whole session on the host the substrate calls use
// (probed live 2026-08-31).
const TEAMS_URL = 'https://teams.cloud.microsoft/';

// How each sign-in drives the browser capture. Only `login --force` clears the
// browser cookies (and with them the 90-day "Stay signed in" cookie). `force`
// and `renew` want a full capture, so a fresh token that another process saved
// does not end them.
const CAPTURE_OPTIONS: Readonly<Record<SignInMode, SignInCaptureOptions>> = {
  cached: { skipCacheProbe: false, keepCookies: true },
  renew: { skipCacheProbe: true, keepCookies: true },
  force: { skipCacheProbe: true },
  silent: { skipCacheProbe: true, keepCookies: true, silent: true },
};

// The browser did not start in time. It says nothing about the sign-in, so the
// error has a code of its own: no caller may clear the cookies because of it.
const launchTimedOut = (what: string, needed = ''): Result<never, AuthError> =>
  err({ type: 'auth_failed', message: `${launchTimeoutMessage(what, launchTimeoutMs())}${needed}`, code: BROWSER_LAUNCH_TIMEOUT_CODE });

const needsPerson = (doubtful: boolean): Result<never, AuthError> =>
  err({
    type: 'auth_failed',
    ...(doubtful ? { cause: 'doubtful_page' } : {}),
    message:
      'Microsoft asks for your password or your second factor, so the sign-in could not renew itself. Run `{auth-bin} login --renew` in a terminal and complete the sign-in.',
    code: SIGN_IN_NEEDS_PERSON_CODE,
  });

const notRenewed = (why: string): Result<never, AuthError> =>
  err({
    type: 'auth_failed',
    message: `The sign-in could not renew itself this time: ${why}. The browser cookies are kept, and a later run tries again. To sign in now, run \`{auth-bin} login --renew\`.`,
    code: SIGN_IN_NOT_RENEWED_CODE,
  });

// A sign-in that gave no token: the browser did not start, a silent sign-in met
// a page that waits for a person, or nobody finished it.
const noSignIn = ({ elevated, needsPerson: personNeeded, doubtfulPage }: BothTokensResult): Result<never, AuthError> => {
  if (personNeeded === true) return needsPerson(doubtfulPage === true);
  return !elevated.ok && elevated.reason === 'launch_timeout' ? launchTimedOut('sign-in') : err({ type: 'auth_cancelled' });
};

// What the person must do before any browser can start. Playwright names its own
// command there, which installs into the folder that other projects clean.
const missingBrowser = (message: string): { readonly why: string; readonly remedy: string } | undefined => {
  if (message.includes("Executable doesn't exist"))
    return { why: 'no browser is installed that this program can start', remedy: 'Run `{auth-bin} install-browser` in a terminal, or install Edge or Chrome' };
  if (message.includes('Host system is missing dependencies'))
    return { why: 'the browser lacks libraries of this system', remedy: 'Run `{auth-bin} install-browser --with-deps` in a terminal' };
  return undefined;
};

// A capture that threw: the browser is missing, or another reason in its own words.
const threw = (e: unknown, what = ''): Result<never, AuthError> => {
  const message = e instanceof Error ? e.message : String(e);
  const missing = missingBrowser(message);
  if (missing === undefined) return err({ type: 'auth_failed', message: `${what}${message}` });
  return err({ type: 'auth_failed', message: `The sign-in could not open: ${missing.why}. ${missing.remedy}, then try again.`, code: BROWSER_MISSING_CODE });
};

// The message of a silent sign-in goes into files that others can read, so it
// names no folder of the computer. The trace (`ASKMARCEL_TRACE=1`) has all of it.
const withoutHome = (text: string): string => text.replaceAll(homedir(), '~');
const withoutHomeIn = <T>(result: Result<T, AuthError>): Result<T, AuthError> =>
  result.ok || result.error.type === 'auth_cancelled' ? result : err({ ...result.error, message: withoutHome(result.error.message) });

// Playwright puts the whole browser log in its message, with the command line and
// the folder of the profile. The two known causes have their own words, and
// another one keeps its first line.
const browserProblem = (message: string): string => {
  if (message.includes('Missing X server')) return 'Missing X server or $DISPLAY: the browser needs a screen';
  return message.split('\n', 1)[0] ?? 'unknown';
};

// Its own text: a silent sign-in caps the start of the browser, so a longer
// `ASKMARCEL_LAUNCH_TIMEOUT_MS` does not always help here.
const SILENT_LAUNCH_TIMEOUT_MESSAGE =
  'The browser did not start in time, so the sign-in did not renew itself. The sign-in is kept, and a later run tries again. To sign in now, run `{auth-bin} login --renew`.';

// Why a silent sign-in gave no new session. The codes of the browser start, of
// the person and of the token cache stay; every other failure is a try that a
// later run can repeat.
const silentFailure = (error: AuthError): Result<never, AuthError> => {
  if (error.type === 'auth_cancelled') return notRenewed('Microsoft gave no token in time, or there is no network');
  if (error.code === BROWSER_LAUNCH_TIMEOUT_CODE) return err({ ...error, message: SILENT_LAUNCH_TIMEOUT_MESSAGE });
  if (error.code === BROWSER_MISSING_CODE) return err({ ...error, message: `The sign-in did not renew itself. ${error.message}`, code: SIGN_IN_NOT_RENEWED_CODE });
  return error.code === undefined ? notRenewed(browserProblem(error.message)) : err(error);
};

type BrowserRungsDeps = {
  readonly browserAuth: BrowserAuth;
  readonly logger: Logger;
  readonly secondaryTokenCommands: SecondaryTokenCommands;
  readonly acquireBasicViaBrowser: boolean;
  readonly recaptureElevatedViaBrowser: boolean;
  readonly recaptureSecondaryViaBrowser: boolean;
};

// The rungs of the ladder that need a browser, each saving what it captured
// through the ladder's cache access. A rung this session may not use is left out.
const createBrowserRungs = (deps: BrowserRungsDeps, cache: TokenCacheAccess): BrowserRungs => {
  const { browserAuth, logger, secondaryTokenCommands } = deps;
  const { underLock, persistTeams, persistElevated, persistChatsvcagg, persistIc3, redeemMissedSubstrateAtLogin, readSignInMarks, persistSilentTry } = cache;

  // Track the elevated-capture outcome from the most recent
  // browser-acquired session so the login command can surface it to the
  // user via `getLastElevatedOutcome()`. Reset to null on every fresh
  // `acquireViaBrowser` so stale outcomes don't leak across login attempts.
  let lastElevatedOutcome: ElevatedOutcome | null = null;
  let lastChatsvcaggOutcome: ElevatedOutcome | null = null;

  // The chatsvcagg / ic3 bearers a sign-in captured on the side, saved in turn;
  // the first save that fails stops the login with its error.
  const persistSubstrateCaptures = async (chatsvcagg: ChatsvcaggTokenResult, ic3: Ic3TokenResult): Promise<Result<void, AuthError>> => {
    if (chatsvcagg.ok) {
      logger.info('auth.chatsvcagg.captured_at_login', { region: chatsvcagg.region });
      lastChatsvcaggOutcome = { captured: true };
      const saved = await persistChatsvcagg(chatsvcagg.token, chatsvcagg.region);
      if (!saved.ok) return saved;
    } else {
      logger.info('auth.chatsvcagg.skipped_at_login', { reason: chatsvcagg.reason });
      lastChatsvcaggOutcome = { captured: false, reason: chatsvcagg.reason };
    }
    if (!ic3.ok) {
      logger.info('auth.ic3.skipped_at_login', { reason: ic3.reason });
      return ok(undefined);
    }
    logger.info('auth.ic3.captured_at_login', { region: ic3.region });
    return persistIc3(ic3.token, ic3.region);
  };

  // `newSession`: the capture gave a refresh token, so the 24 hours start again.
  type SignedIn = { readonly token: AccessToken; readonly newSession: boolean; readonly substrateCaptured: { readonly chatsvcagg: boolean; readonly ic3: boolean } | null };

  // The browser leg, run while holding the lock: Chromium's own Singleton lock
  // files are cleared at every launch, so only the lock keeps a second browser
  // off the profile.
  const signInViaBrowser = async (mode: SignInMode): Promise<Result<SignedIn, AuthError>> => {
    try {
      // Single-session capture: one Playwright-driven browser window does
      // every capture leg. Opening a SECOND browser at m365.cloud.microsoft
      // for the elevated step flashed a fresh sign-in prompt on federated
      // tenants because the elevated identity's silent-SSO cookies hadn't
      // settled from disk — so we reuse the same browser context: after
      // the Teams token comes through the network listener, the SAME
      // page navigates to m365.cloud.microsoft so cookies stay live in
      // memory. (An earlier auto-heal profile wipe was dropped for the
      // same reason — it wiped the freshly-authenticated Teams cookies
      // and made federated tenants strictly worse.)
      //
      // Substrate (chatsvcagg) round: same teams.microsoft.com session
      // emits the chatsvcagg-audience bearer on its initial chat-list
      // load, so the third capture leg piggy-backs on the existing
      // browser run — zero additional UI prompts.
      const captured = await browserAuth.acquireBothTokens(TEAMS_URL, CAPTURE_OPTIONS[mode]);
      const { teams: result, elevated, chatsvcagg, ic3, fromCache } = captured;
      if (!result) return noSignIn(captured);
      // The poll short-circuited because a concurrent process landed a
      // fresh token in the cache. Do NOT persist (refreshToken is null here —
      // writing would clobber the winner's rotated refresh token) and leave the
      // elevated/chatsvcagg outcomes null: no browser-tested state to report.
      if (fromCache === true) {
        logger.info('auth.ladder.rung', { rung: 'browser_cache_short_circuit' });
        return ok({ token: result.accessToken, newSession: false, substrateCaptured: null });
      }
      const elevatedToken: AccessToken | null = elevated.ok ? elevated.token : null;
      if (elevated.ok) {
        logger.info('auth.elevated.captured_at_login');
        lastElevatedOutcome = { captured: true };
      } else {
        logger.info('auth.elevated.skipped_at_login', { reason: elevated.reason });
        lastElevatedOutcome = { captured: false, reason: elevated.reason };
      }
      const savedTeams = await persistTeams(result.accessToken, result.refreshToken, elevatedToken);
      if (!savedTeams.ok) return savedTeams;
      const savedSubstrate = await persistSubstrateCaptures(chatsvcagg, ic3);
      if (!savedSubstrate.ok) return savedSubstrate;
      logger.info('auth.ladder.rung', { rung: 'browser' });
      return ok({ token: result.accessToken, newSession: Boolean(result.refreshToken), substrateCaptured: { chatsvcagg: chatsvcagg.ok, ic3: ic3.ok } });
    } catch (e) {
      return threw(e);
    }
  };

  // A forced or renewed login redeems the substrate tokens the browser missed
  // AFTER the sign-in released the lock: the redemptions take the lock themselves.
  const acquireViaBrowser = async (mode: SignInMode): Promise<Result<AccessToken, AuthError>> => {
    const signedIn = await underLock('browser', async () => signInViaBrowser(mode));
    if (!signedIn.ok) return signedIn;
    const captured = signedIn.value.substrateCaptured;
    if (mode !== 'cached' && captured !== null) await redeemMissedSubstrateAtLogin(captured.chatsvcagg, captured.ic3);
    return ok(signedIn.value.token);
  };

  // A second page in a row that asks for a person is taken as true.
  const personIn = (failed: Result<unknown, AuthError>, last: SilentTry | undefined): { readonly needs_person: boolean; readonly doubtful: boolean } => {
    const { code, cause } = !failed.ok && failed.error.type === 'auth_failed' ? failed.error : {};
    return { needs_person: code === SIGN_IN_NEEDS_PERSON_CODE, doubtful: cause === 'doubtful_page' && last?.needsPerson !== true };
  };

  // With no browser no window opened, so it is no try and gives no pause: the record
  // of the last one comes back, and the first run after the install renews the session.
  const sameAsBefore = (last: SilentTry | undefined): SilentOutcome => ({
    at: last === undefined ? 0 : Math.floor(Date.now() / 1000) - last.secondsAgo,
    needs_person: last?.needsPerson === true,
    doubtful: last?.doubtful === true,
    failures: last?.failures ?? 1,
    started: false,
  });
  const isMissingBrowser = (signedIn: Result<SignedIn, AuthError>): boolean =>
    !signedIn.ok && signedIn.error.type === 'auth_failed' && signedIn.error.code === BROWSER_MISSING_CODE;

  // The pause is saved before the window opens: a process that is killed there, or
  // a cache that cannot be written, must not give a new window in each run.
  const captureSilently = async (last: SilentTry | undefined): Promise<Result<SignedIn, AuthError>> => {
    const failures = (last?.failures ?? 0) + 1;
    const paused = await persistSilentTry({ needs_person: false, failures, started: true });
    if (!paused.ok) return paused;
    const signedIn = await signInViaBrowser('silent');
    if (signedIn.ok && signedIn.value.newSession) return signedIn;
    const failed = signedIn.ok ? notRenewed('Microsoft gave no refresh token') : silentFailure(signedIn.error);
    const saved = await persistSilentTry(isMissingBrowser(signedIn) ? sameAsBefore(last) : { ...personIn(failed, last), failures, started: false });
    return saved.ok ? failed : saved;
  };

  // Undefined when the session is still the one that was judged.
  const changedMeanwhile = (judged: SignInMarks['session'], { signedIn, session }: SignInMarks): Result<undefined, AuthError> | undefined => {
    // A logout removed the session, and only a person can start one again.
    if (!signedIn) return err({ type: 'auth_failed', message: NOBODY_SIGNED_IN_MESSAGE, code: SIGN_IN_NEEDS_PERSON_CODE });
    // A session with no known end is not a renewed one.
    return session === undefined || session.endsAt === judged?.endsAt ? undefined : ok(undefined);
  };

  // `login --keep-alive`. The person of another sign-in can hold the lock for
  // minutes, so the session and the last try are read when the turn comes: another
  // process can have renewed the session, or its own silent sign-in failed.
  const signInSilently: KeepAlive['signInSilently'] = async ({ judged, pauseAfter }) => {
    const signedIn = await underLock<SignedIn | undefined>('browser', async () => {
      const marks = await readSignInMarks();
      const changed = changedMeanwhile(judged, marks);
      if (changed !== undefined) return changed;
      return pauseAfter(marks.lastTry) ?? captureSilently(marks.lastTry);
    });
    if (!signedIn.ok) return withoutHomeIn(signedIn);
    const captured = signedIn.value?.substrateCaptured;
    if (captured) await redeemMissedSubstrateAtLogin(captured.chatsvcagg, captured.ic3);
    return ok(undefined);
  };

  // Concurrent first-time auth was racing — two parallel commands would
  // both fall through to acquireViaBrowser, one would win and one would
  // return `auth_cancelled` from the lost Playwright context. Cache the
  // in-flight browser-acquire promise so concurrent callers share one
  // login attempt. Cleared on settle (success or failure) so the next call
  // re-checks the cache instead of returning a stale failure.
  let inFlightBrowserAcquire: Promise<Result<AccessToken, AuthError>> | null = null;
  const acquireViaBrowserShared = (mode: SignInMode): Promise<Result<AccessToken, AuthError>> => {
    if (inFlightBrowserAcquire !== null) {
      logger.info('auth.ladder.rung', { rung: 'browser_shared_in_flight' });
      return inFlightBrowserAcquire;
    }
    const launched = acquireViaBrowser(mode);
    inFlightBrowserAcquire = launched.finally(() => {
      inFlightBrowserAcquire = null;
    });
    return inFlightBrowserAcquire;
  };

  // Distinct errors per failure mode (launch-hang, navigation failure,
  // silent-SSO timeout) so an LLM gets actionable remediation rather than a
  // one-size-fits-all message. Only a browser that did not start has a code:
  // `login` then stops, where it goes on after the other failures.
  type SecondaryTier = keyof SecondaryTokenCommands;
  const recaptureFailed = (tier: SecondaryTier, reason: ElevatedFailureReason, messageOf: (reason: ElevatedFailureReason) => string): Result<never, AuthError> =>
    reason === 'launch_timeout' ? launchTimedOut(tier, neededByNote(secondaryTokenCommands[tier])) : err({ type: 'auth_failed', message: messageOf(reason) });

  const recoverableElevatedFailureMessage = (reason: ElevatedFailureReason): string => {
    const needed = neededByNote(secondaryTokenCommands.elevated);
    if (reason === 'navigation_failed') {
      return `elevated capture failed: navigation to m365.cloud.microsoft did not complete — network issue, corp-proxy block, or tenant policy. Check connectivity and retry. If persistent, the commands that need the elevated token will be unavailable.${needed}`;
    }
    return `${ssoTimeoutMessage('elevated', 'm365.cloud.microsoft', '20 s, or in 5 minutes when a person waits')}${needed}`;
  };

  const recaptureElevated = async (options?: { readonly awaitSignIn?: boolean }): Promise<Result<AccessToken, AuthError>> =>
    underLock('browser', async () => recaptureElevatedHoldingLock(options));
  const recaptureElevatedHoldingLock = async (options?: { readonly awaitSignIn?: boolean }): Promise<Result<AccessToken, AuthError>> => {
    try {
      const captured = await browserAuth.acquireElevatedToken(options);
      if (!captured.ok) {
        return recaptureFailed('elevated', captured.reason, recoverableElevatedFailureMessage);
      }
      const saved = await persistElevated(captured.token);
      if (!saved.ok) return saved;
      logger.info('auth.elevated.recaptured');
      return ok(captured.token);
    } catch (e) {
      return threw(e, 'elevated capture threw: ');
    }
  };

  // Same in-flight serialization for the elevated path — concurrent callers
  // share one Playwright instance instead of racing.
  let inFlightElevatedRecapture: Promise<Result<AccessToken, AuthError>> | null = null;
  const recaptureElevatedShared = (options?: { readonly awaitSignIn?: boolean }): Promise<Result<AccessToken, AuthError>> => {
    // A caller willing to wait for a sign-in that JOINS a fail-fast capture
    // already in flight inherits the fail-fast behaviour. Deliberate: the
    // browser is already open and driving it twice is worse than one retry.
    if (inFlightElevatedRecapture !== null) {
      logger.info('auth.elevated.shared_in_flight');
      return inFlightElevatedRecapture;
    }
    const launched = recaptureElevated(options);
    inFlightElevatedRecapture = launched.finally(() => {
      inFlightElevatedRecapture = null;
    });
    return inFlightElevatedRecapture;
  };

  const recoverableChatsvcaggFailureMessage = (reason: ElevatedFailureReason): string => {
    const needed = neededByNote(secondaryTokenCommands.chatsvcagg);
    if (reason === 'navigation_failed') {
      return 'chatsvcagg capture failed: navigation to teams.cloud.microsoft did not complete — network issue, corp-proxy block, or tenant policy. Check connectivity and retry. If persistent, the Teams chat-content commands will be unavailable.';
    }
    return `${ssoTimeoutMessage('chatsvcagg', 'teams.cloud.microsoft', '20 s')}${needed}`;
  };

  const recaptureChatsvcagg = async (): Promise<Result<AccessToken, AuthError>> => underLock('browser', async () => recaptureChatsvcaggHoldingLock());
  const recaptureChatsvcaggHoldingLock = async (): Promise<Result<AccessToken, AuthError>> => {
    try {
      const captured = await browserAuth.acquireChatsvcaggToken();
      if (!captured.ok) {
        return recaptureFailed('chatsvcagg', captured.reason, recoverableChatsvcaggFailureMessage);
      }
      const saved = await persistChatsvcagg(captured.token, captured.region);
      if (!saved.ok) return saved;
      logger.info('auth.chatsvcagg.recaptured', { region: captured.region });
      return ok(captured.token);
    } catch (e) {
      return threw(e, 'chatsvcagg capture threw: ');
    }
  };

  let inFlightChatsvcaggRecapture: Promise<Result<AccessToken, AuthError>> | null = null;
  const recaptureChatsvcaggShared = (): Promise<Result<AccessToken, AuthError>> => {
    if (inFlightChatsvcaggRecapture !== null) {
      logger.info('auth.chatsvcagg.shared_in_flight');
      return inFlightChatsvcaggRecapture;
    }
    const launched = recaptureChatsvcagg();
    inFlightChatsvcaggRecapture = launched.finally(() => {
      inFlightChatsvcaggRecapture = null;
    });
    return inFlightChatsvcaggRecapture;
  };

  const recoverableIc3FailureMessage = (reason: ElevatedFailureReason): string => {
    const needed = neededByNote(secondaryTokenCommands.ic3);
    if (reason === 'navigation_failed') {
      return 'ic3 capture failed: navigation to teams.cloud.microsoft did not complete — network issue, corp-proxy block, or tenant policy. Check connectivity and retry. If persistent, the chat-history command will be unavailable.';
    }
    return `${ssoTimeoutMessage('ic3', 'teams.cloud.microsoft', '20 s')}${needed}`;
  };

  const recaptureIc3 = async (): Promise<Result<AccessToken, AuthError>> => underLock('browser', async () => recaptureIc3HoldingLock());
  const recaptureIc3HoldingLock = async (): Promise<Result<AccessToken, AuthError>> => {
    try {
      const captured = await browserAuth.acquireIc3Token();
      if (!captured.ok) {
        return recaptureFailed('ic3', captured.reason, recoverableIc3FailureMessage);
      }
      const saved = await persistIc3(captured.token, captured.region);
      if (!saved.ok) return saved;
      logger.info('auth.ic3.recaptured', { region: captured.region });
      return ok(captured.token);
    } catch (e) {
      return threw(e, 'ic3 capture threw: ');
    }
  };

  let inFlightIc3Recapture: Promise<Result<AccessToken, AuthError>> | null = null;
  const recaptureIc3Shared = (): Promise<Result<AccessToken, AuthError>> => {
    if (inFlightIc3Recapture !== null) {
      logger.info('auth.ic3.shared_in_flight');
      return inFlightIc3Recapture;
    }
    const launched = recaptureIc3();
    inFlightIc3Recapture = launched.finally(() => {
      inFlightIc3Recapture = null;
    });
    return inFlightIc3Recapture;
  };

  return {
    signIn: deps.acquireBasicViaBrowser ? acquireViaBrowserShared : undefined,
    signInSilently: deps.acquireBasicViaBrowser ? signInSilently : undefined,
    recaptureElevated: deps.recaptureElevatedViaBrowser ? recaptureElevatedShared : undefined,
    recaptureChatsvcagg: deps.recaptureSecondaryViaBrowser ? recaptureChatsvcaggShared : undefined,
    recaptureIc3: deps.recaptureSecondaryViaBrowser ? recaptureIc3Shared : undefined,
    close: () => browserAuth.close(),
    lastElevatedOutcome: () => lastElevatedOutcome,
    lastChatsvcaggOutcome: () => lastChatsvcaggOutcome,
  };
};

const createAuthManagerFromApi = (
  browserAuth: BrowserAuth,
  cachePath: string,
  browserProfileDir: string,
  logger: Logger,
  fs: FileSystem & AtomicFileWrites,
  recaptureSecondaryViaBrowser: boolean = true,
  secondaryTokenCommands: SecondaryTokenCommands = NO_SECONDARY_TOKEN_COMMANDS,
  acquireBasicViaBrowser: boolean = true,
  // Elevated gets its OWN browser gate, separate from chatsvcagg / ic3. Those two
  // self-heal headlessly from the shared refresh token, so a browser adds nothing
  // for them until that token is dead, and then a full sign-in is due anyway.
  // Elevated carries no refresh token, so its only question is whether a browser is
  // permitted; an interactive session answers yes and refreshes it in ~17s of silent
  // SSO against the persistent profile. Defaults to the shared flag so every existing
  // caller keeps the behaviour it had.
  recaptureElevatedViaBrowser: boolean = recaptureSecondaryViaBrowser,
  // The token endpoint is the ONE network call the ladder makes. Injectable so
  // a test can exercise the refresh path without POSTing a bogus refresh token
  // to login.microsoftonline.com for real: five did, and passed or timed out at
  // the 5s test limit depending on Microsoft's latency (2026-08-31), which made
  // the suite's result a property of the network. Defaults to the global, so
  // every existing caller is unchanged.
  fetchFn?: FetchFn,
  // The machine-wide lock around every redemption, sign-in and sign-out.
  // Injectable so a test can stand in another process and a clock it controls.
  lock?: TokenCacheLock,
  // A person is watching, so a held lock is waited on as long as a sign-in may
  // take. Its own input: an elevated-only session opens no basic sign-in, yet a
  // person at the terminal is still there. Defaults to the basic gate, as before.
  interactive: boolean = acquireBasicViaBrowser
): TokenLadder =>
  createAuthLadder({
    cachePath,
    browserProfileDir,
    logger,
    fs,
    secondaryTokenCommands,
    interactive,
    fetchFn,
    lock,
    browserRungs: (cache) =>
      createBrowserRungs({ browserAuth, logger, secondaryTokenCommands, acquireBasicViaBrowser, recaptureElevatedViaBrowser, recaptureSecondaryViaBrowser }, cache),
  });

const defaultFileSystem = (): FileSystem & AtomicFileWrites => (typeof globalThis.Bun !== 'undefined' ? createBunFileSystem() : createNodeFileSystem());

// The same resolver `browser-auth.ts` and the composition root use, so `logout`
// wipes the folder `login` signs in with.
const defaultBrowserProfileDir = (): string => resolveAuthPaths(homedir(), process.env).browserProfile;

/**
 * Probe the token cache for a fresh access token. Handed to the browser
 * capture so its poll loop can short-circuit the multi-minute dance
 * when a concurrent process refreshes first (AAD rotates SPA refresh tokens,
 * so the loser of the race cannot refresh and falls into the browser leg).
 * Exported for the composition test; pure read, never writes.
 */
const createFreshCachedTokenProbe = (fs: FileSystem, cachePath: string): (() => Promise<string | null>) => {
  return async () => {
    const cached = await fs.readJson<{ access_token?: string }>(cachePath);
    if (!cached.ok || typeof cached.value.access_token !== 'string') return null;
    const validated = accessToken(cached.value.access_token);
    return validated.ok ? validated.value : null;
  };
};

// Progress lines go to stderr so "waiting on the user's sign-in" is
// distinguishable from a hang; stdout stays reserved for the JSON envelope.
const stderrProgress = (line: string): void => {
  process.stderr.write(`${line}\n`);
};

// Every browser rung is off. An unset elevated gate follows the shared one, as
// in createAuthManagerFromApi.
const opensNoBrowser = (deps: {
  readonly acquireBasicViaBrowser?: boolean;
  readonly recaptureSecondaryViaBrowser?: boolean;
  readonly recaptureElevatedViaBrowser?: boolean;
}): boolean => deps.acquireBasicViaBrowser === false && deps.recaptureSecondaryViaBrowser === false && deps.recaptureElevatedViaBrowser !== true;

const createAuthManager = (deps: {
  cachePath: string;
  logger: Logger;
  fs?: FileSystem & AtomicFileWrites;
  browserProfileDir?: string;
  recaptureSecondaryViaBrowser?: boolean;
  secondaryTokenCommands?: SecondaryTokenCommands;
  acquireBasicViaBrowser?: boolean;
  recaptureElevatedViaBrowser?: boolean;
  // A person at the terminal: a held lock is waited on as long as a sign-in may
  // take, not twenty seconds. Unset, it follows the basic browser gate.
  interactive?: boolean;
  // The seam a test uses to see how the browser is built; production uses Playwright.
  createBrowser?: typeof createBrowserAuth;
  // The seam a test uses to stand in another process holding the lock.
  lock?: TokenCacheLock;
}): TokenLadder => {
  const fs = deps.fs ?? defaultFileSystem();
  const browserProfileDir = deps.browserProfileDir ?? defaultBrowserProfileDir();
  // An agent, an MCP server or a piped run: no rung may open a browser, so none
  // is built and the ladder fails fast where a browser would have been.
  if (opensNoBrowser(deps)) {
    const { cachePath, logger, secondaryTokenCommands, lock } = deps;
    return createAuthLadder({ cachePath, browserProfileDir, logger, fs, secondaryTokenCommands, interactive: deps.interactive ?? false, lock });
  }
  // `profileDir` here too: the sign-in browser used its own default while
  // `logout` wiped this folder, so a custom profile was signed into in one place
  // and wiped in another.
  const browserAuth = (deps.createBrowser ?? createBrowserAuth)({
    logger: deps.logger,
    fs,
    freshCachedToken: createFreshCachedTokenProbe(fs, deps.cachePath),
    onProgress: stderrProgress,
    profileDir: browserProfileDir,
  });
  return createAuthManagerFromApi(
    browserAuth,
    deps.cachePath,
    browserProfileDir,
    deps.logger,
    fs,
    deps.recaptureSecondaryViaBrowser,
    deps.secondaryTokenCommands,
    deps.acquireBasicViaBrowser,
    deps.recaptureElevatedViaBrowser,
    undefined,
    deps.lock,
    deps.interactive
  );
};

export { createAuthManager, createAuthManagerFromApi, createFreshCachedTokenProbe, stderrProgress };

import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { AuthError, KeepAlive, SessionEnd, SilentTry } from '../ports/auth-session.ts';
import { SIGN_IN_NEEDS_PERSON_CODE, SIGN_IN_NOT_RENEWED_CODE } from '../ports/auth-session.ts';
import type { TokenReport } from '../ports/token-report.ts';
import type { SessionReport } from './session-report.ts';
import { sessionReport } from './session-report.ts';

/*
 * `login --keep-alive`: the sign-in looks at itself. A program runs it before a
 * long step or on a schedule. It opens a window only when the session is close
 * to its end or Entra refuses its refresh token, one time, and it waits for no
 * person. No network is no reason for a window while the session is good.
 */

// Longer than a normal run, and two tries for a job that runs each hour.
const RENEW_BEFORE_END_SECONDS = 2 * 60 * 60;
// A window that waits for a person can also send a request to a phone, so the
// next one comes late. A slow browser or no network is tried again soon.
const PAUSE_NEEDS_PERSON_SECONDS = 6 * 60 * 60;
// Each failure in a row doubles this pause, up to one hour.
const PAUSE_NOT_RENEWED_SECONDS = 15 * 60;
const LONGEST_PAUSE_NOT_RENEWED_SECONDS = 60 * 60;

const NOT_AUTHENTICATED_CODE = 'not_authenticated';
const NO_SIGN_IN = 'Nobody is signed in on this computer, and the first sign-in needs a person. Run `{auth-bin} login` in a terminal.';
// `--renew`, because a plain `login` opens no window while the session is good.
const PAUSED_NEEDS_PERSON =
  'Microsoft asked for your password or your second factor at the last try, so no new window opened. Run `{auth-bin} login --renew` in a terminal and complete the sign-in.';
const PAUSED_NOT_RENEWED =
  'The last try to renew the sign-in failed a short time ago, so no new window opened. A later run tries again. To sign in now, run `{auth-bin} login --renew`.';

type KeepAliveSource = TokenReport & { readonly keepAlive?: KeepAlive };
type LoginFlags = { readonly force?: boolean; readonly renew?: boolean; readonly keepAlive?: boolean };
type KeepAliveReport = { readonly status: 'authenticated'; readonly renewed: boolean; readonly session: SessionReport };

// `--force` and `--renew` are for a person, so each of them wins over `--keep-alive`.
const isAskedFor = ({ force, renew, keepAlive }: LoginFlags): boolean => keepAlive === true && force !== true && renew !== true;

const failed = (code: string, message: string): Result<never, AuthError> => err({ type: 'auth_failed', message, code });
const report = (renewed: boolean, session: SessionEnd | undefined): Result<KeepAliveReport, AuthError> => ok({ status: 'authenticated', renewed, session: sessionReport(session) });

const pauseSecondsAfter = ({ needsPerson, failures }: SilentTry): number =>
  needsPerson ? PAUSE_NEEDS_PERSON_SECONDS : Math.min(PAUSE_NOT_RENEWED_SECONDS * 2 ** (failures - 1), LONGEST_PAUSE_NOT_RENEWED_SECONDS);

const pauseOf = (last: SilentTry | undefined): Result<never, AuthError> | undefined => {
  if (last === undefined || last.secondsAgo < 0 || last.secondsAgo >= pauseSecondsAfter(last)) return undefined;
  return last.needsPerson ? failed(SIGN_IN_NEEDS_PERSON_CODE, PAUSED_NEEDS_PERSON) : failed(SIGN_IN_NOT_RENEWED_CODE, PAUSED_NOT_RENEWED);
};

// A sign-in that works a little longer is good news for the caller: its run can start.
const withTimeLeft = (error: AuthError, works: boolean, session: SessionEnd | undefined): AuthError => {
  if (error.type !== 'auth_failed' || !works || session === undefined || session.endsInSeconds <= 0) return error;
  return { ...error, message: `${error.message} The present sign-in works until ${session.endsAt} at the latest.` };
};

// The failures of the basic token that a new session can cure. The others stop the
// check: another sign-in runs, or the token cache cannot be written.
const CURED_BY_A_SESSION: ReadonlyArray<string | undefined> = [NOT_AUTHENTICATED_CODE, SIGN_IN_NOT_RENEWED_CODE];
const cannotStart = (basic: Result<unknown, AuthError>): boolean => !basic.ok && basic.error.type === 'auth_failed' && !CURED_BY_A_SESSION.includes(basic.error.code);
const wasRefused = (basic: Result<unknown, AuthError>): boolean => !basic.ok && basic.error.type === 'auth_failed' && basic.error.code === NOT_AUTHENTICATED_CODE;

const isFarFromEnd = (session: SessionEnd | undefined): boolean => session !== undefined && session.endsInSeconds > RENEW_BEFORE_END_SECONDS;

const renewSession = async (source: KeepAliveSource, keepAlive: KeepAlive): Promise<Result<KeepAliveReport, AuthError>> => {
  const renewed = pauseOf(await keepAlive.lastFailedTry()) ?? (await keepAlive.signInSilently());
  if (!renewed.ok) return renewed;
  const after = await source.getTokenInfo();
  return report(true, after.ok ? after.value.session : undefined);
};

const execute = async (source: KeepAliveSource): Promise<Result<KeepAliveReport, AuthError>> => {
  const { keepAlive } = source;
  if (keepAlive === undefined) return failed(SIGN_IN_NEEDS_PERSON_CODE, NO_SIGN_IN);

  // Asks Entra when the basic token is old: only a refused refresh token shows
  // a session that a policy of the organization ended early.
  const basic = await keepAlive.refreshBasic();
  if (!basic.ok && cannotStart(basic)) return basic;
  // Read after the wait for the basic token: another process can have renewed the
  // session meanwhile, and the old end would open a second window.
  const info = await source.getTokenInfo();
  if (!info.ok) return failed(SIGN_IN_NEEDS_PERSON_CODE, NO_SIGN_IN);
  const { session, refreshTokenCached } = info.value;
  if (refreshTokenCached && isFarFromEnd(session) && !wasRefused(basic)) return basic.ok ? report(false, session) : err(withTimeLeft(basic.error, true, session));
  const renewed = await renewSession(source, keepAlive);
  return renewed.ok ? renewed : err(withTimeLeft(renewed.error, basic.ok, session));
};

export { execute, isAskedFor };
export type { KeepAliveReport };

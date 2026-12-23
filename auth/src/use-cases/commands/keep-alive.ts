import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { AuthError, KeepAlive, SessionEnd, SilentRequest, SilentTry } from '../ports/auth-session.ts';
import { NOBODY_SIGNED_IN_MESSAGE, SIGN_IN_NEEDS_PERSON_CODE, SIGN_IN_NOT_RENEWED_CODE } from '../ports/auth-session.ts';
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
// `--renew`, because a plain `login` opens no window while the session is good.
const PAUSED_NEEDS_PERSON =
  'Microsoft asked for your password or your second factor at the last try, so no new window opened. Run `{auth-bin} login --renew` in a terminal and complete the sign-in.';
const PAUSED_NOT_RENEWED =
  'The last try to renew the sign-in failed a short time ago, so no new window opened. A later run tries again. To sign in now, run `{auth-bin} login --renew`.';

const NOT_REACHED =
  'The sign-in page of Microsoft could not be reached, so the sign-in did not renew itself and no window opened. The network or the service can be down. A later run tries again.';

type KeepAliveSource = TokenReport & { readonly keepAlive?: KeepAlive };
type LoginFlags = { readonly force?: boolean; readonly renew?: boolean; readonly keepAlive?: boolean };
type KeepAliveReport = { readonly status: 'authenticated'; readonly renewed: boolean; readonly session: SessionReport };

// `--force` and `--renew` are for a person, so each of them wins over `--keep-alive`.
const isAskedFor = ({ force, renew, keepAlive }: LoginFlags): boolean => keepAlive === true && force !== true && renew !== true;

const failed = (code: string, message: string): Result<never, AuthError> => err({ type: 'auth_failed', message, code });
const report = (renewed: boolean, session: SessionEnd | undefined): Result<KeepAliveReport, AuthError> => ok({ status: 'authenticated', renewed, session: sessionReport(session) });

// A page that is not of Microsoft can be another page than the sign-in, so one more
// try comes before the session ends: after half of the time that was left.
const personPauseSeconds = ({ doubtful, secondsAgo }: SilentTry, session: SessionEnd | undefined): number => {
  const leftAtTheTry = (session?.endsInSeconds ?? 0) + secondsAgo;
  return doubtful && session !== undefined && leftAtTheTry > 0 ? Math.min(leftAtTheTry / 2, PAUSE_NEEDS_PERSON_SECONDS) : PAUSE_NEEDS_PERSON_SECONDS;
};

const pauseSecondsAfter = (last: SilentTry, session: SessionEnd | undefined): number =>
  last.needsPerson ? personPauseSeconds(last, session) : Math.min(PAUSE_NOT_RENEWED_SECONDS * 2 ** (last.failures - 1), LONGEST_PAUSE_NOT_RENEWED_SECONDS);

const pauseOf = (last: SilentTry | undefined, session: SessionEnd | undefined): Result<never, AuthError> | undefined => {
  if (last === undefined || last.secondsAgo < 0 || last.secondsAgo >= pauseSecondsAfter(last, session)) return undefined;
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

const renewSession = async (source: KeepAliveSource, keepAlive: KeepAlive, session: SessionEnd | undefined): Promise<Result<KeepAliveReport, AuthError>> => {
  const pauseAfter: SilentRequest['pauseAfter'] = (last) => pauseOf(last, session);
  const last = await keepAlive.lastFailedTry();
  // The window of another process can be open now. Then this one waits for its turn,
  // and looks at the pause there. A record that still says "started" at that time is
  // the one of a killed process, and it gives the pause too.
  const paused = last?.started === true ? undefined : pauseAfter(last);
  if (paused !== undefined) return paused;
  // With no network a window shows nothing, so it is no try and gives no pause.
  if (!(await keepAlive.canReachMicrosoft())) return failed(SIGN_IN_NOT_RENEWED_CODE, NOT_REACHED);
  const renewed = await keepAlive.signInSilently({ judged: session, pauseAfter });
  if (!renewed.ok) return renewed;
  const after = await source.getTokenInfo();
  return report(true, after.ok ? after.value.session : undefined);
};

// A logout can come while this process waits for its turn. Then no sign-in works any more.
const failureNow = async (source: KeepAliveSource, error: AuthError, works: boolean): Promise<Result<never, AuthError>> => {
  const now = await source.getTokenInfo();
  return now.ok ? err(withTimeLeft(error, works, now.value.session)) : failed(SIGN_IN_NEEDS_PERSON_CODE, NOBODY_SIGNED_IN_MESSAGE);
};

const execute = async (source: KeepAliveSource): Promise<Result<KeepAliveReport, AuthError>> => {
  const { keepAlive } = source;
  if (keepAlive === undefined) return failed(SIGN_IN_NEEDS_PERSON_CODE, NOBODY_SIGNED_IN_MESSAGE);

  // Asks Entra when the basic token is old: only a refused refresh token shows
  // a session that a policy of the organization ended early.
  const basic = await keepAlive.refreshBasic();
  if (!basic.ok && cannotStart(basic)) return basic;
  // Read after the wait for the basic token: another process can have renewed the
  // session meanwhile, and the old end would open a second window.
  const info = await source.getTokenInfo();
  if (!info.ok) return failed(SIGN_IN_NEEDS_PERSON_CODE, NOBODY_SIGNED_IN_MESSAGE);
  const { session, refreshTokenCached } = info.value;
  if (refreshTokenCached && isFarFromEnd(session) && !wasRefused(basic)) return basic.ok ? report(false, session) : err(withTimeLeft(basic.error, true, session));
  const renewed = await renewSession(source, keepAlive, session);
  return renewed.ok ? renewed : failureNow(source, renewed.error, basic.ok);
};

export { execute, isAskedFor };
export type { KeepAliveReport };

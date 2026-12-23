import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeAuthManager } from '../../test-helpers/auth-manager-fake.ts';
import type { AuthLadder } from '../../test-helpers/auth-manager-fake.ts';
import type { AuthError, KeepAlive, SessionEnd, SilentTry } from '../ports/auth-session.ts';
import { execute } from './keep-alive.ts';

// `login --keep-alive`: run at any time, by a program. It opens a window only
// when the session is close to its end, and never waits for a person.

const HOUR = 3600;
const ENDS_AT = '2026-12-22T20:00:00.000Z';
const NEW_SESSION: SessionEnd = { endsAt: '2026-12-23T18:00:00.000Z', endsInSeconds: 24 * HOUR };
const failure = (code: string, message = 'why it failed'): Result<never, AuthError> => err({ type: 'auth_failed' as const, message, code });

type Situation = {
  readonly endsInSeconds?: number;
  readonly refreshTokenCached?: boolean;
  readonly refreshBasic?: KeepAlive['refreshBasic'];
  readonly lastTry?: SilentTry;
  readonly silentSignIn?: () => ReturnType<KeepAlive['signInSilently']>;
  // What the cache holds when the turn of this process comes, after its wait.
  readonly tryAtItsTurn?: SilentTry;
  readonly offline?: boolean;
};
type Fake = AuthLadder & { readonly windows: () => number };

const signedIn = ({ endsInSeconds, refreshTokenCached = true, refreshBasic, lastTry, silentSignIn, tryAtItsTurn, offline = false }: Situation): Fake => {
  let windows = 0;
  let session: SessionEnd | undefined = endsInSeconds === undefined ? undefined : { endsAt: ENDS_AT, endsInSeconds };
  const usual = fakeAuthManager();
  const auth = fakeAuthManager({
    getTokenInfo: async () => {
      const info = await usual.getTokenInfo();
      return info.ok ? ok({ ...info.value, refreshTokenCached, ...(session === undefined ? {} : { session }) }) : info;
    },
    keepAlive: {
      refreshBasic: refreshBasic ?? (async () => ok(accessTokenUnsafe('tok'))),
      lastFailedTry: async () => lastTry,
      canReachMicrosoft: async () => !offline,
      signInSilently: async ({ pauseAfter }) => {
        const paused = pauseAfter(tryAtItsTurn ?? lastTry);
        if (paused !== undefined) return paused;
        windows += 1;
        const result = await (silentSignIn ?? (async () => ok(undefined)))();
        if (result.ok) session = NEW_SESSION;
        return result;
      },
    },
  });
  return Object.assign(auth, { windows: () => windows });
};

describe('a sign-in that is not close to its end', () => {
  it('stays as it is, with no window', async () => {
    const auth = signedIn({ endsInSeconds: 2 * HOUR + 1 });
    expect(await execute(auth)).toEqual(ok({ status: 'authenticated', renewed: false, session: { endsAt: ENDS_AT, endsInSeconds: 2 * HOUR + 1 } }));
    expect(auth.windows()).toBe(0);
  });
});

describe('a sign-in that needs a new session', () => {
  it.each([
    ['ends in 2 hours', { endsInSeconds: 2 * HOUR }],
    ['ended in the night', { endsInSeconds: -9 * HOUR }],
    ['has no known end', {}],
    ['has no refresh token', { endsInSeconds: 20 * HOUR, refreshTokenCached: false }],
    ['ends soon, also when Microsoft gave no answer', { endsInSeconds: HOUR, refreshBasic: async () => failure('sign_in_not_renewed') }],
    ['was ended early by the organization', { endsInSeconds: 20 * HOUR, refreshBasic: async () => failure('not_authenticated') }],
  ] satisfies ReadonlyArray<[string, Situation]>)('is renewed with one window when it %s', async (_name, situation) => {
    const auth = signedIn(situation);
    expect(await execute(auth)).toEqual(ok({ status: 'authenticated', renewed: true, session: NEW_SESSION }));
    expect(auth.windows()).toBe(1);
  });
});

describe('a computer where the sign-in cannot renew itself', () => {
  it('asks for a person, with no window, when nobody signed in there', async () => {
    const auth = Object.assign(signedIn({}), { getTokenInfo: async () => failure('not_authenticated') });
    const result = await execute(auth);
    expect(result).toMatchObject({ ok: false, error: { code: 'sign_in_needs_person', message: expect.stringContaining('Run `{auth-bin} login`') } });
    expect(auth.windows()).toBe(0);
  });

  it('asks for a person when the session keeps no token on this computer', async () => {
    expect(await execute(fakeAuthManager())).toMatchObject({ ok: false, error: { code: 'sign_in_needs_person' } });
  });

  it('opens no window when Microsoft gives no answer and the session is good: a later run asks again', async () => {
    const auth = signedIn({ endsInSeconds: 20 * HOUR, refreshBasic: async () => failure('sign_in_not_renewed', 'No answer.') });
    expect(await execute(auth)).toEqual(failure('sign_in_not_renewed', `No answer. The present sign-in works until ${ENDS_AT} at the latest.`));
    expect(auth.windows()).toBe(0);
  });

  it.each(['sign_in_in_progress', 'token_cache_unwritable'])('opens no window after %s, and gives that code', async (code) => {
    const auth = signedIn({ endsInSeconds: HOUR, refreshBasic: async () => failure(code) });
    expect(await execute(auth)).toEqual(failure(code));
    expect(auth.windows()).toBe(0);
  });
});

describe('a silent sign-in that failed', () => {
  it('gives its code, and says until when the sign-in still works', async () => {
    const auth = signedIn({ endsInSeconds: HOUR, silentSignIn: async () => failure('sign_in_needs_person', 'Microsoft asks.') });
    expect(await execute(auth)).toEqual(failure('sign_in_needs_person', `Microsoft asks. The present sign-in works until ${ENDS_AT} at the latest.`));
  });

  it.each([
    ['ended', { endsInSeconds: -1 }],
    ['was refused by Entra', { endsInSeconds: HOUR, refreshBasic: async () => failure('not_authenticated') }],
  ] satisfies ReadonlyArray<[string, Situation]>)('promises no more time when the session %s', async (_name, situation) => {
    const auth = signedIn({ ...situation, silentSignIn: async () => failure('sign_in_not_renewed', 'No network.') });
    expect(await execute(auth)).toEqual(failure('sign_in_not_renewed', 'No network.'));
  });

  it('says that nobody is signed in, and promises no time, after a logout meanwhile', async () => {
    let signedOut = false;
    const silentSignIn = async (): ReturnType<KeepAlive['signInSilently']> => {
      signedOut = true;
      return failure('sign_in_needs_person', 'Microsoft asks.');
    };
    const usual = signedIn({ endsInSeconds: HOUR, silentSignIn });
    const auth = Object.assign({ ...usual }, { getTokenInfo: async () => (signedOut ? failure('not_authenticated') : usual.getTokenInfo()) });
    const result = await execute(auth);
    expect(result).toMatchObject({ ok: false, error: { code: 'sign_in_needs_person', message: expect.stringMatching(/^Nobody is signed in/) } });
    expect(result).toMatchObject({ error: { message: expect.not.stringContaining('works until') } });
  });

  it('passes a cancelled sign-in on as it is', async () => {
    const auth = signedIn({ endsInSeconds: HOUR, silentSignIn: async () => err({ type: 'auth_cancelled' }) });
    expect(await execute(auth)).toEqual(err({ type: 'auth_cancelled' }));
  });
});

describe('the pause after a failed try', () => {
  const lastTry = (secondsAgo: number, needsPerson: boolean, failures = 1): Situation => ({
    endsInSeconds: -1,
    lastTry: { secondsAgo, needsPerson, failures, started: false, doubtful: false },
  });

  it.each([
    ['a person was needed 6 hours ago less a second', lastTry(6 * HOUR - 1, true), 'sign_in_needs_person'],
    ['a try failed 15 minutes ago less a second', lastTry(15 * 60 - 1, false), 'sign_in_not_renewed'],
    ['the second try failed 30 minutes ago less a second', lastTry(30 * 60 - 1, false, 2), 'sign_in_not_renewed'],
    ['the ninth try failed an hour ago less a second', lastTry(HOUR - 1, false, 9), 'sign_in_not_renewed'],
  ])('opens no window when %s', async (_name, situation, code) => {
    const auth = signedIn(situation);
    expect(await execute(auth)).toMatchObject({ ok: false, error: { code, message: expect.stringContaining('`{auth-bin} login --renew`') } });
    expect(auth.windows()).toBe(0);
  });

  it.each([
    ['a person was needed 6 hours ago', lastTry(6 * HOUR, true)],
    ['a try failed 15 minutes ago', lastTry(15 * 60, false)],
    ['the second try failed 30 minutes ago', lastTry(30 * 60, false, 2)],
    ['the ninth try failed an hour ago', lastTry(HOUR, false, 9)],
    ['the clock of the computer went back', lastTry(-1, true)],
  ])('ends when %s', async (_name, situation) => {
    const auth = signedIn(situation);
    expect((await execute(auth)).ok).toBe(true);
    expect(auth.windows()).toBe(1);
  });
});

describe('a second process that starts while the window of the first one is open', () => {
  const failedTry: SilentTry = { secondsAgo: 5, needsPerson: false, failures: 1, started: false, doubtful: false };
  const openWindow: SilentTry = { ...failedTry, started: true };

  it('waits for its turn, and does not say that the last try failed', async () => {
    const silentSignIn = async (): ReturnType<KeepAlive['signInSilently']> => ok(undefined);
    const auth = signedIn({ endsInSeconds: HOUR, lastTry: openWindow, tryAtItsTurn: { ...failedTry, secondsAgo: 60 * 60 }, silentSignIn });
    expect((await execute(auth)).ok).toBe(true);
  });

  it('opens no window when the first one was killed: its record still says that it started', async () => {
    const auth = signedIn({ endsInSeconds: HOUR, lastTry: openWindow });
    expect(await execute(auth)).toMatchObject({ ok: false, error: { code: 'sign_in_not_renewed' } });
    expect(auth.windows()).toBe(0);
  });

  it('opens one 15 minutes after the first one was killed', async () => {
    const auth = signedIn({ endsInSeconds: HOUR, lastTry: { ...openWindow, secondsAgo: 15 * 60 } });
    expect((await execute(auth)).ok).toBe(true);
    expect(auth.windows()).toBe(1);
  });
});

describe('a run with no network', () => {
  it.each([
    ['ends soon', { endsInSeconds: HOUR }],
    ['ended', { endsInSeconds: -1 }],
    ['has no refresh token', { endsInSeconds: 20 * HOUR, refreshTokenCached: false }],
  ] satisfies ReadonlyArray<[string, Situation]>)('opens no window when the session %s', async (_name, situation) => {
    const auth = signedIn({ ...situation, offline: true });
    expect(await execute(auth)).toMatchObject({ ok: false, error: { code: 'sign_in_not_renewed', message: expect.stringContaining('could not be reached') } });
    expect(auth.windows()).toBe(0);
  });
});

describe('the pause after a page that is not of Microsoft', () => {
  // The try was made when the session had `leftAtTry` seconds to live.
  const after = (secondsAgo: number, leftAtTry: number, doubtful = true): Situation => ({
    endsInSeconds: leftAtTry - secondsAgo,
    lastTry: { secondsAgo, needsPerson: true, failures: 1, started: false, doubtful },
  });

  it.each([
    ['half of the time that was left is over', after(HOUR, 2 * HOUR), 1],
    ['less than half of that time is over', after(HOUR - 1, 2 * HOUR), 0],
    ['6 hours are over, and much time was left', after(6 * HOUR, 20 * HOUR), 1],
    ['less than 6 hours are over, and much time was left', after(6 * HOUR - 1, 14 * HOUR), 0],
    ['the page was the one of Microsoft', after(HOUR, 2 * HOUR, false), 0],
    ['the session had ended before the try', after(HOUR, -1), 0],
  ])('when %s', async (_name, situation, windows) => {
    const refreshBasic = async (): Promise<Result<never, AuthError>> => failure('not_authenticated');
    const auth = signedIn({ ...situation, refreshBasic });
    await execute(auth);
    expect(auth.windows()).toBe(windows);
  });

  it('stays 6 hours when the end of the session is not known', async () => {
    const auth = signedIn({ lastTry: { secondsAgo: 5 * HOUR, needsPerson: true, failures: 1, started: false, doubtful: true } });
    await execute(auth);
    expect(auth.windows()).toBe(0);
  });
});

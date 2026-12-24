import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '@ask-marcel/office-core/domain/access-token.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { AuthError, AuthManager } from './auth.ts';
import { createAuthManagerFromApi } from './auth-browser.ts';
import type { BrowserAuth, ElevatedFailureReason } from './browser-auth.ts';
import { launchTimeoutMessage } from './browser-capture-texts.ts';

// An agent with no person near it obeys these texts. `logout` deletes the
// browser profile and its 90-day "Stay signed in" cookie, so it is the last
// advice, and the text gives its cost.

const managerAfter = (reason: ElevatedFailureReason): AuthManager => {
  const failed = { ok: false as const, reason };
  const browser: BrowserAuth = {
    acquireBothTokens: async () => ({ teams: null, elevated: failed, chatsvcagg: failed, ic3: failed }),
    acquireElevatedToken: async () => failed,
    acquireChatsvcaggToken: async () => failed,
    acquireIc3Token: async () => failed,
    close: async () => undefined,
  };
  return createAuthManagerFromApi(browser, '/virtual/cache.json', '/virtual/profile', createLoggerFake(), createFileSystemFake());
};

type Capture = readonly [string, (auth: AuthManager) => Promise<Result<AccessToken, AuthError>>];
const CAPTURES: ReadonlyArray<Capture> = [
  ['elevated', (auth) => auth.getElevatedAccessToken()],
  ['chatsvcagg', (auth) => auth.getChatsvcaggAccessToken()],
  ['ic3', (auth) => auth.getIc3AccessToken()],
];
const SIGN_IN: Capture = ['sign-in', (auth) => auth.getAccessToken()];

const failureOf = (result: Result<AccessToken, AuthError>): { readonly message: string; readonly code?: string } =>
  !result.ok && result.error.type === 'auth_failed' ? result.error : { message: '' };

// Every part is in the text, in this order.
const expectInOrder = (text: string, parts: ReadonlyArray<string>): void => {
  const positions = parts.map((part) => text.indexOf(part));
  expect(positions).not.toContain(-1);
  expect(positions).toEqual(positions.toSorted((a, b) => a - b));
};

describe('the text of a browser that did not start', () => {
  it.each([...CAPTURES, SIGN_IN])('%s: the sign-in is kept, try again, and logout last', async (what, ask) => {
    const { message, code } = failureOf(await ask(managerAfter('launch_timeout')));
    expect(code).toBe('browser_launch_timeout');
    expectInOrder(message, [
      `${what} browser launch timed out after 60 s`,
      'The sign-in is kept',
      'try again',
      '`ASKMARCEL_LAUNCH_TIMEOUT_MS` to more than 60000',
      'logout',
      'a password is necessary',
    ]);
  });

  it('gives the limit that was in force', () => {
    const message = launchTimeoutMessage('elevated', 90_000);
    expect(message).toContain('timed out after 90 s. The sign-in is kept');
    expect(message).toContain('to more than 90000');
    expect(message).toContain('`ASKMARCEL_TRACE=1` names the browser that failed.');
  });

  it('ends with the cost of logout when no command is known to need the token', async () => {
    const { message } = failureOf(await managerAfter('launch_timeout').getAccessToken());
    expect(message).toEndWith('and then a password is necessary.');
  });
});

// The PowerShell 5.1 of Windows refuses `&&`, so a line that joins two commands fails there.
describe('the last advice of both texts', () => {
  it.each(['launch_timeout', 'sso_timeout'] as const)('after %s names logout and login as two commands, each to run by itself', async (reason) => {
    const { message } = failureOf(await managerAfter(reason).getElevatedAccessToken());
    expect(message).toContain('un `{auth-bin} logout`, then run `{auth-bin} login`: this deletes');
    expect(message).not.toContain('&&');
  });
});

describe('the text of a page that gave no token', () => {
  it.each([...CAPTURES])('%s: the sign-in is kept, a plain login, and logout last', async (what, ask) => {
    const { message, code } = failureOf(await ask(managerAfter('sso_timeout')));
    expect(code).toBeUndefined();
    expectInOrder(message, [`${what} token capture timed out`, 'The sign-in is kept', 'try again', 'run `{auth-bin} login` in a terminal', 'logout', 'a password is necessary']);
  });

  it('gives the two time limits of the elevated capture, and the one of a chat capture', async () => {
    const elevated = failureOf(await managerAfter('sso_timeout').getElevatedAccessToken()).message;
    const chat = failureOf(await managerAfter('sso_timeout').getChatsvcaggAccessToken()).message;
    expect(elevated).toContain('m365.cloud.microsoft gave no token in 20 s, or in 5 minutes when a person waits.');
    expect(chat).toContain('teams.cloud.microsoft gave no token in 20 s. The sign-in is kept');
  });
});

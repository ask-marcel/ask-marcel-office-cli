import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeAuthManager } from '../../test-helpers/auth-manager-fake.ts';
import type { AuthError } from '../ports/auth-session.ts';
import { execute as login } from './login.ts';

// A browser that did not start says nothing about the sign-in, so `login` stops
// with that error. It opens no second browser on a slow computer.

type SignIn = { readonly force?: boolean; readonly renew?: boolean } | undefined;

const loginAfter = async (failure: AuthError): Promise<{ readonly result: unknown; readonly signIns: ReadonlyArray<SignIn> }> => {
  const signIns: SignIn[] = [];
  const auth = fakeAuthManager({
    getAccessToken: async (options) => {
      signIns.push(options);
      return ok(accessTokenUnsafe('tok'));
    },
    getCachedElevatedInfo: async () => ({ available: false, expiresInSeconds: undefined, scopes: [] }),
    getElevatedAccessToken: async () => err(failure),
  });
  return { result: await login(auth), signIns };
};

describe('a plain login whose elevated capture fails', () => {
  it('gives the error of a browser that did not start, and starts no other sign-in', async () => {
    const failure: AuthError = { type: 'auth_failed', message: 'the browser did not start', code: 'browser_launch_timeout' };
    expect(await loginAfter(failure)).toEqual({ result: err(failure), signIns: [undefined] });
  });

  it.each([
    ['an error with another code', { type: 'auth_failed', message: 'busy', code: 'sign_in_in_progress' }],
    ['a cancelled sign-in', { type: 'auth_cancelled' }],
  ] as const)('runs the full capture with the cookies kept after %s', async (_name, failure) => {
    expect((await loginAfter(failure)).signIns).toEqual([undefined, { renew: true }]);
  });
});

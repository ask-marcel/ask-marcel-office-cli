import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { fakeAuthManager } from '../../test-helpers/auth-manager-fake.ts';
import type { AuthError } from '../ports/auth-session.ts';
import { execute as login } from './login.ts';

describe('a plain login on a computer with no browser', () => {
  it('stops at the first error, and does not try the same browser a second time', async () => {
    const failure: AuthError = { type: 'auth_failed', message: 'no browser is installed', code: 'browser_missing' };
    const signIns: unknown[] = [];
    const auth = fakeAuthManager({
      getAccessToken: async (options) => {
        signIns.push(options);
        return ok(accessTokenUnsafe('tok'));
      },
      getCachedElevatedInfo: async () => ({ available: false, expiresInSeconds: undefined, scopes: [] }),
      getElevatedAccessToken: async () => err(failure),
    });
    expect(await login(auth)).toEqual(err(failure));
    expect(signIns).toEqual([undefined]);
  });
});

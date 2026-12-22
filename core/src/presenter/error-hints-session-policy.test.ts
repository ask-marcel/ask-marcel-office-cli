import { describe, expect, it } from 'bun:test';
import { findErrorHint } from './error-hints.ts';

describe('the hint for a sign-in session that ended before 24 hours', () => {
  it('says that a policy of the organization can make the session shorter', () => {
    const message = 'The token helper gave no basic token: exit code 1, errorCode not_authenticated, cause session_ended, 640 bytes on stdout.';
    expect(findErrorHint(message, 'not_authenticated')?.hint).toContain('a sign-in policy of your organization can make it shorter');
  });
});

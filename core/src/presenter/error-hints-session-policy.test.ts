import { describe, expect, it } from 'bun:test';
import { findErrorHint } from './error-hints.ts';

describe('the hint for a sign-in session that ended before 24 hours', () => {
  const message = 'The token helper gave no basic token: exit code 1, errorCode not_authenticated, cause session_ended, 640 bytes on stdout.';
  const hint = findErrorHint(message, 'not_authenticated')?.hint;

  it('says that a policy of the organization can make the session shorter', () => {
    expect(hint).toContain('a sign-in policy of your organization can make it shorter');
  });

  it('says what to do when a plain login opens no browser', () => {
    expect(hint).toContain('If it opens no browser, add `--renew`');
  });

  it('does not promise that status knows the end that a policy sets', () => {
    expect(hint).toContain('`{auth-bin} status` shows the predicted end of the new session, and a policy can end it earlier');
  });
});

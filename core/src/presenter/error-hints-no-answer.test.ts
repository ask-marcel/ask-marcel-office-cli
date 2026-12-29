import { describe, expect, it } from 'bun:test';
import { findErrorHint } from './error-hints.ts';

// When Microsoft gave no usable answer to a renewal, the sign-in can still be good.
// The hint says to try again first, and not that there is no session.

const told = (tier: string, code: string, why: string): string =>
  `The token helper gave no ${tier} token: exit code 1, errorCode ${code}, ${why}, 212 bytes on stdout. Run it by hand (\`{auth-bin} token --tier ${tier}\`) to read its message and remedy.`;

describe('the hint for a renewal that got no answer', () => {
  it.each([
    ['basic', 'not_authenticated'],
    ['ic3', 'secondary_token_unavailable'],
  ])('tells to try the %s token again before a sign-in', (tier, code) => {
    const result = findErrorHint(told(tier, code, 'reason no_answer'), code);
    expect(result?.source).toBe('cli');
    expect(result?.hint).toContain('the network or the service can be down');
    expect(result?.hint).toContain('Try again');
    expect(result?.hint).not.toContain('No Microsoft 365 session is available');
  });

  it('keeps the sign-in hint for a renewal that Entra refused', () => {
    expect(findErrorHint(told('basic', 'not_authenticated', 'reason refused, AADSTS50173'), 'not_authenticated')?.hint).toContain('Run `{auth-bin} login`');
  });

  it('keeps the hint of an ended session when the reason follows the cause', () => {
    const message = told('basic', 'not_authenticated', 'cause session_ended, reason refused, AADSTS70043');
    expect(findErrorHint(message, 'not_authenticated')?.hint).toContain('The sign-in session ended');
  });
});

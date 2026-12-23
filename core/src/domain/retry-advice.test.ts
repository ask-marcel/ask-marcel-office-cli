import { expect, it } from 'bun:test';
import { withoutRetryAdvice } from './retry-advice.ts';

it.each([
  ['fetch failed (POST /me/messages) — transient; retry once before treating as permanent', 'fetch failed (POST /me/messages)'],
  ['UnknownError: (likely a transient backend glitch; retry once. If persistent, report.)', 'UnknownError: (likely a transient backend glitch. If persistent, report.)'],
  ['Access is denied.', 'Access is denied.'],
])('takes the advice to try again out of an error: %s', (message, rest) => {
  expect(withoutRetryAdvice(message)).toBe(rest);
});

import { describe, expect, it } from 'bun:test';
import type { ProcessRunResult } from '../use-cases/ports/process-runner.ts';
import { readHelperAnswer } from './token-helper-answer.ts';

// The token helper adds the reason of a failed renewal to its failure line, and the
// AADSTS code when Entra refused. The reader names them in its message, so a caller
// can tell a refusal from a network that is down. Only a known reason and a plain
// code get through.

const messageFor = (extra: Readonly<Record<string, unknown>>): string => {
  const line = { errorCode: 'not_authenticated', tier: 'basic', message: 'helper text', remedy: 'helper remedy', ...extra };
  const run: ProcessRunResult = { exitCode: 1, stdout: `${JSON.stringify(line)}\n` };
  const result = readHelperAnswer('basic', run);
  if (result.ok || result.error.type !== 'auth_failed') throw new Error('expected an auth_failed error');
  return result.error.message;
};

describe("reading the reason in the token helper's failure line", () => {
  it('names a refusal and the code of Entra', () => {
    expect(messageFor({ reason: 'refused', aadsts: 'AADSTS50173' })).toContain('errorCode not_authenticated, reason refused, AADSTS50173, ');
  });

  it('names a renewal that got no answer', () => {
    expect(messageFor({ reason: 'no_answer' })).toContain('errorCode not_authenticated, reason no_answer, ');
  });

  it('keeps the cause of an ended session before the reason', () => {
    expect(messageFor({ cause: 'session_ended', reason: 'refused', aadsts: 'AADSTS70043' })).toContain('cause session_ended, reason refused, AADSTS70043, ');
  });

  it.each(['something-secret', 7, null])('drops a reason that it does not know: %p', (reason) => {
    expect(messageFor({ reason })).not.toContain('reason');
  });

  it.each(['eyJsecret', 'AADSTS', 'AADSTS1 eyJsecret', 'xAADSTS1', 'AADSTS12345678901', 50173, null])('drops a code that is not a plain AADSTS code: %p', (aadsts) => {
    const message = messageFor({ reason: 'refused', aadsts });
    expect(message).toContain('reason refused, ');
    expect(message).not.toContain('AADSTS');
    expect(message).not.toContain('secret');
  });
});

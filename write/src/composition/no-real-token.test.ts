import { describe, expect, it } from 'bun:test';
import { existsSync } from 'node:fs';
import { createWriteClient } from './write-client.ts';

// The guard of scripts/no-token-preload.ts, held for a test that forgets each fake. Without the guard the call is never
// made: this test must not be the one that starts the helper of a real sign-in.
const NO_HELPER = /[/\\]ask-marcel-no-home-\d+[/\\]no-token-helper$/;

describe('a test never gets a real token', () => {
  it('a client with no fake at all stops with no token, and names the program that did not start', async () => {
    const helper = process.env['ASKMARCEL_TOKEN_COMMAND'] ?? '';
    expect(helper).toMatch(NO_HELPER);
    expect(existsSync(helper)).toBe(false);
    expect(Object.keys(process.env).filter((name) => name.startsWith('ASKMARCEL_TOKEN_'))).toEqual(['ASKMARCEL_TOKEN_COMMAND']);

    const answer = await createWriteClient().get('/me');

    expect(answer).toMatchObject({ ok: false, error: { type: 'auth_failed' } });
    expect(answer.ok ? '' : answer.error.message).toContain(`The token helper ${helper} could not be started`);
  });
});

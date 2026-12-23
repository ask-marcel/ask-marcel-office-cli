import { afterEach, describe, expect, it, setSystemTime } from 'bun:test';
import { unsignedJwt } from '../test-helpers/jwt.ts';
import { isTokenFresh } from './jwt-utils.ts';

const NOW = Date.parse('2026-12-20T10:00:00Z');

describe('the last second of a fresh token', () => {
  afterEach(() => {
    setSystemTime();
  });

  it('is the one before the buffer starts: at the start of the buffer the token is renewed', () => {
    setSystemTime(new Date(NOW));
    const exp = NOW / 1000 + 300;

    expect(isTokenFresh(unsignedJwt({ exp: exp + 1 }))).toBe(true);
    expect(isTokenFresh(unsignedJwt({ exp }))).toBe(false);
  });
});

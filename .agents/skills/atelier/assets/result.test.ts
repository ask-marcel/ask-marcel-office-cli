/*
 * Test for the shipped Result helpers. Copy it alongside result.ts into src/domain/: the file is in
 * the 100% coverage tier and the 90% mutation gate, and until 2026-12-22 the checklist created it
 * with no test, so a repository bootstrapped to the letter failed both.
 */
import { describe, expect, test } from 'bun:test';
import type { Result } from './result.ts';
import { andThen, err, mapError, mapResult, ok, unwrap } from './result.ts';

const half = (n: number): Result<number, string> => (n % 2 === 0 ? ok(n / 2) : err('odd'));
const failed: Result<number, string> = err('offline');

describe('a Result carries a value or an error, never both', () => {
  test('ok carries its value', () => {
    expect(ok(4)).toEqual({ ok: true, value: 4 });
  });

  test('err carries its error', () => {
    expect(err('offline')).toEqual({ ok: false, error: 'offline' });
  });
});

describe('the helpers act on one side and pass the other through', () => {
  test('mapResult changes a success', () => {
    expect(mapResult(half(8), (n) => n + 1)).toEqual({ ok: true, value: 5 });
  });

  test('mapResult passes a failure through', () => {
    expect(mapResult(failed, (n) => n + 1)).toEqual({ ok: false, error: 'offline' });
  });

  test('mapError changes a failure', () => {
    expect(mapError(failed, (reason) => reason.length)).toEqual({ ok: false, error: 7 });
  });

  test('mapError passes a success through', () => {
    expect(mapError(half(8), (reason) => reason.length)).toEqual({ ok: true, value: 4 });
  });

  test('andThen runs the next step on a success', () => {
    expect(andThen(half(8), half)).toEqual({ ok: true, value: 2 });
  });

  test('andThen stops at the first failure', () => {
    expect(andThen(failed, half)).toEqual({ ok: false, error: 'offline' });
  });

  test('unwrap gives the value of a success', () => {
    expect(unwrap(half(8))).toBe(4);
  });

  test('unwrap on a failure throws, naming the error', () => {
    expect(() => unwrap(failed)).toThrow('unwrap on err: "offline"');
  });
});

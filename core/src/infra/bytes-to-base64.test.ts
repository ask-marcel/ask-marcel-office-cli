import { describe, expect, it } from 'bun:test';
import { toBase64 } from './graph-request.ts';

// The plain way, letter by letter, as the measure.
const letterByLetter = (bytes: Uint8Array): string => btoa(Array.from(bytes, (byte) => String.fromCharCode(byte)).join(''));

// The same bytes on each computer and in each run.
const pseudoRandom = (length: number, seed: number): Uint8Array => {
  const bytes = new Uint8Array(length);
  let state = seed;
  for (let at = 0; at < length; at += 1) {
    state = (state * 48_271) % 2_147_483_647;
    bytes[at] = state % 256;
  }
  return bytes;
};

describe('the base64 of the bytes of a file', () => {
  it.each([
    [0, ''],
    [1, '+g=='],
    [2, '+vs='],
    [3, '+vv8'],
    [4, '+vv8/Q=='],
    [5, '+vv8/f4='],
    [6, '+vv8/f7/'],
    [7, '+vv8/f7/AA=='],
    [8, '+vv8/f7/AAE='],
    [9, '+vv8/f7/AAEC'],
    [10, '+vv8/f7/AAECAw=='],
  ])('is right for %i bytes, with its fill signs', (length, expected) => {
    const bytes = Uint8Array.from({ length }, (_, at) => 250 + at);
    expect(toBase64(bytes)).toBe(expected);
  });

  it('holds each of the 256 values of a byte', () => {
    const bytes = Uint8Array.from({ length: 256 }, (_, value) => value);
    expect(toBase64(bytes)).toBe(letterByLetter(bytes));
  });

  it('holds only the bytes of a view into a larger buffer', () => {
    const whole = Uint8Array.from({ length: 64 }, (_, at) => at * 3);
    expect(toBase64(whole.subarray(5, 21))).toBe(letterByLetter(whole.slice(5, 21)));
    expect(toBase64(whole.subarray(7, 7))).toBe('');
  });

  it('is the same as letter by letter for bytes of many lengths', () => {
    for (let length = 1; length <= 5000; length += 137) {
      const bytes = pseudoRandom(length, length + 1);
      expect(toBase64(bytes)).toBe(letterByLetter(bytes));
    }
  });
});

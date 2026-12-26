import { describe, expect, it } from 'bun:test';
import { buildMediaResponse } from './media-files.ts';

const letterByLetter = (bytes: Uint8Array): string => btoa(Array.from(bytes, (byte) => String.fromCharCode(byte)).join(''));

const base64Of = (bytes: Uint8Array): string | undefined => buildMediaResponse([{ path: 'word/media/a.png', bytes }]).media[0]?.base64;

describe('the base64 of a picture', () => {
  it('is right for 0 to 10 bytes, with its fill signs', () => {
    for (let length = 0; length <= 10; length += 1) {
      const bytes = Uint8Array.from({ length }, (_, at) => 250 + at);
      expect(base64Of(bytes)).toBe(letterByLetter(bytes));
    }
    expect(base64Of(new Uint8Array([250]))).toBe('+g==');
  });

  it('holds each of the 256 values of a byte', () => {
    const bytes = Uint8Array.from({ length: 256 }, (_, value) => value);
    expect(base64Of(bytes)).toBe(letterByLetter(bytes));
  });

  it('holds only the bytes of a view into a larger buffer, as a picture cut out of a file', () => {
    const whole = Uint8Array.from({ length: 64 }, (_, at) => at * 3);
    expect(base64Of(whole.subarray(5, 21))).toBe(letterByLetter(whole.slice(5, 21)));
  });
});

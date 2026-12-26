import { describe, expect, it } from 'bun:test';
import { bytesToBase64 } from './base64.ts';

const letterByLetter = (bytes: Uint8Array): string => btoa(Array.from(bytes, (byte) => String.fromCharCode(byte)).join(''));

describe('bytesToBase64, for bytes of each length and place', () => {
  it('is right for 0 to 10 bytes, with its fill signs', () => {
    for (let length = 0; length <= 10; length += 1) {
      const bytes = Uint8Array.from({ length }, (_, at) => 250 + at);
      expect(bytesToBase64(bytes)).toBe(letterByLetter(bytes));
    }
    expect(bytesToBase64(new Uint8Array([250, 251]))).toBe('+vs=');
  });

  it('holds only the bytes of a view into a larger buffer', () => {
    const whole = Uint8Array.from({ length: 64 }, (_, at) => at * 3);
    expect(bytesToBase64(whole.subarray(5, 21))).toBe(letterByLetter(whole.slice(5, 21)));
    expect(bytesToBase64(whole.subarray(7, 7))).toBe('');
  });

  it('is the same as letter by letter for a text of many letters', () => {
    const text = new TextEncoder().encode('Zoë, 1,234 €, ✓\n'.repeat(500));
    expect(bytesToBase64(text)).toBe(letterByLetter(text));
  });
});

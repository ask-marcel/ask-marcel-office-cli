import { describe, expect, it } from 'bun:test';
import { formatError } from './format-error.ts';

describe('the text of a thrown value that is no Error', () => {
  it('is its name when it is empty: null and undefined are never an empty line', () => {
    expect(formatError(null)).toBe('null');
    expect(formatError(undefined)).toBe('undefined');
  });

  it('is the text itself, with no quotes around it, also when it looks like JSON or is empty', () => {
    for (const text of ['', 'null', '{"a":1}', 'a "quoted" word']) expect(formatError(text)).toBe(text);
  });

  it('is the JSON of a list', () => {
    expect(formatError(['a', 1])).toBe('["a",1]');
  });

  it('is the message of an Error of any kind, also an empty one', () => {
    expect(formatError(new TypeError('no such name'))).toBe('no such name');
    expect(formatError(new Error('outer', { cause: new Error('inner') }))).toBe('outer');
    expect(formatError(new Error('empty', {}))).toBe('empty');
  });
});

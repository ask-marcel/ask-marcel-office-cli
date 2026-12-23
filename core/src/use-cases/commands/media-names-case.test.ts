import { describe, expect, it } from 'bun:test';
import { withDestinations } from './media-items.ts';

// The usual disk of macOS and Windows takes `Logo.png` and `logo.png` for one
// file: the second image replaced the first with no message on the command
// line, and over MCP the call always failed (review, 2026-12-23).

const namesOf = (paths: ReadonlyArray<string>): ReadonlyArray<string> =>
  withDestinations(
    '/w',
    paths.map((path) => ({ path, base64: 'QUJD' }))
  ).map(({ dest }) => dest);

describe('two images whose names are one name on some disks', () => {
  it.each([
    ['only the case differs', ['Logo.png', 'logo.PNG', 'LOGO.png'], ['/w/Logo.png', '/w/logo-2.PNG', '/w/LOGO-3.png']],
    ['an accent is written in two ways', ['caf\u00e9.png', 'cafe\u0301.png'], ['/w/caf\u00e9.png', '/w/cafe\u0301-2.png']],
    ['the numbered name is there too', ['a.png', 'A-2.png', 'A.png'], ['/w/a.png', '/w/A-2.png', '/w/A-3.png']],
  ])('get two names when %s', (_label, paths, names) => {
    expect(namesOf(paths)).toEqual(names);
  });

  it('keep their names when they differ', () => {
    expect(namesOf(['a.png', 'b.png'])).toEqual(['/w/a.png', '/w/b.png']);
  });
});

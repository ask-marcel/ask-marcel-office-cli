import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';
import { tokenHelperLocation } from './token-helper-location.ts';

const AUTH_EXE = join('/opt', 'ask-marcel', 'ask-marcel-office-auth.exe');

describe('the token helper location that the auth bin records', () => {
  it('records the bin itself as the helper when the bin is a compiled program', () => {
    // A compiled program reports a self path in the virtual folder of Bun, which is not on disk.
    const selfPath = join('B:', '~BUN', 'root', 'ask-marcel-office-auth.exe');
    expect(tokenHelperLocation({ execPath: AUTH_EXE, selfPath, version: '1.0.0', compiled: true })).toStrictEqual({ execPath: AUTH_EXE, compiled: true, version: '1.0.0' });
  });

  it('records the runtime and the token entry next to the bin when the bin runs from a script', () => {
    const node = join('/usr', 'local', 'bin', 'node');
    const bundle = join('/opt', 'ask-marcel', 'dist');
    expect(tokenHelperLocation({ execPath: node, selfPath: join(bundle, 'cli.js'), version: '1.0.0', compiled: false })).toStrictEqual({
      execPath: node,
      entry: join(bundle, 'token.js'),
      version: '1.0.0',
    });
    const source = join('/work', 'auth', 'src');
    expect(tokenHelperLocation({ execPath: node, selfPath: join(source, 'main.ts'), version: '1.0.0', compiled: false })).toStrictEqual({
      execPath: node,
      entry: join(source, 'token.ts'),
      version: '1.0.0',
    });
  });
});

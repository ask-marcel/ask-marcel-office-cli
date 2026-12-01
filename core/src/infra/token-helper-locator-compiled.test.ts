import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import type { FileSystemFake } from '../test-helpers/filesystem-fake.ts';
import type { TokenHelperLocatorDeps } from './token-helper-locator.ts';
import { locateTokenHelper } from './token-helper-locator.ts';

// A program built with `bun build --compile` is the auth bin and its own token
// helper: the locator file names the program only, with `compiled: true`.
const LOCATOR = '/home/me/.ask-marcel/token-helper.json';
const AUTH_EXE = '/opt/ask-marcel/ask-marcel-office-auth';
const WIN_AUTH_EXE = 'C:\\tools\\ask-marcel-office-auth.exe';
const ON_PATH = { command: 'ask-marcel-office-auth', args: ['token'] };

const locate = (fs: FileSystemFake, extra: Partial<TokenHelperLocatorDeps> = {}): ReturnType<typeof locateTokenHelper> =>
  locateTokenHelper({ env: {}, locatorPath: LOCATOR, fs, platform: 'linux', execPath: '/usr/local/bin/node', ...extra });

const withFiles = (files: Record<string, string>): FileSystemFake => {
  const fs = createFileSystemFake();
  for (const [path, content] of Object.entries(files)) fs.seed(path, content);
  return fs;
};

const compiledLocator = (execPath: unknown, compiled: unknown = true): string => JSON.stringify({ execPath, compiled, version: '1.0.0' });

describe('finding the token helper of a compiled auth bin', () => {
  it('runs the compiled auth bin with the token argument when the locator file names a compiled bin that is still there', async () => {
    const fs = withFiles({ [LOCATOR]: compiledLocator(AUTH_EXE), [AUTH_EXE]: '' });
    expect(await locate(fs)).toEqual(ok({ command: AUTH_EXE, args: ['token'] }));
    const onWindows = withFiles({ [LOCATOR]: compiledLocator(WIN_AUTH_EXE), [WIN_AUTH_EXE]: 'MZ' });
    expect(await locate(onWindows, { platform: 'win32' })).toEqual(ok({ command: WIN_AUTH_EXE, args: ['token'] }));
  });

  it('only looks for the compiled auth bin, never reads it: a 120 MB program is not loaded to find the helper', async () => {
    const files = withFiles({ [LOCATOR]: compiledLocator(AUTH_EXE), [AUTH_EXE]: '' });
    const read: string[] = [];
    const fs: FileSystemFake = {
      ...files,
      readBytes: async (path) => {
        read.push(path);
        return files.readBytes(path);
      },
    };
    expect(await locate(fs)).toEqual(ok({ command: AUTH_EXE, args: ['token'] }));
    expect(read).toEqual([]);
  });

  it('ignores a compiled locator whose bin is gone, and continues to PATH', async () => {
    expect(await locate(withFiles({ [LOCATOR]: compiledLocator(AUTH_EXE) }))).toEqual(ok(ON_PATH));
  });

  it('ignores a compiled locator with a relative execPath, or with a compiled value that is not true, even when the bin is there', async () => {
    // Every path below is there, so only the shape check can send the locator to PATH.
    for (const held of [
      compiledLocator('ask-marcel-office-auth'),
      compiledLocator('bin/ask-marcel-office-auth'),
      compiledLocator(42),
      compiledLocator(AUTH_EXE, 'true'),
      compiledLocator(AUTH_EXE, 1),
      compiledLocator(AUTH_EXE, false),
      compiledLocator(AUTH_EXE, null),
      JSON.stringify({ execPath: AUTH_EXE, version: '1.0.0' }),
    ]) {
      const fs = withFiles({ [LOCATOR]: held, [AUTH_EXE]: '', 'ask-marcel-office-auth': '', 'bin/ask-marcel-office-auth': '' });
      expect(await locate(fs)).toEqual(ok(ON_PATH));
    }
  });
});

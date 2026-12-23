import { describe, expect, it } from 'bun:test';
import { existsSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import * as os from 'node:os';
import { dirname, join } from 'node:path';
import * as logout from '../use-cases/commands/logout.ts';
import { buildAuthDeps } from './build-auth-deps.ts';

// The guard of scripts/no-token-preload.ts. Each case asks for the home folder first and stops when it can be a real one:
// without the guard, this file must not be the one that signs a person out.
type Os = typeof os;
type WithDefault = Os & { readonly default: Os };
const NO_HOME = /[/\\]ask-marcel-no-home-\d+$/;

const awayHome = (): string => {
  expect(os.homedir()).toMatch(NO_HOME);
  return os.homedir();
};

describe('a test never comes to the sign-in folder of a real person', () => {
  it('the home folder is a made-up one under each name of the module, and the rest of the module is there', async () => {
    const home = awayHome();
    const [node, plain] = (await Promise.all([import('node:os'), import('os')])) as unknown as readonly [WithDefault, WithDefault];

    expect([node.default.homedir(), plain.homedir(), plain.default.homedir()]).toEqual([home, home, home]);
    expect([process.env['HOME'], process.env['USERPROFILE']]).toEqual([home, home]);
    expect([os.tmpdir(), plain.tmpdir(), node.default.tmpdir(), plain.EOL]).toEqual([dirname(home), dirname(home), dirname(home), os.EOL]);
  });

  it('a logout with no home deletes the token cache of the made-up home folder', async () => {
    const home = awayHome();
    const cache = join(home, '.ask-marcel', 'token-cache.json');
    mkdirSync(dirname(cache), { recursive: true });
    try {
      writeFileSync(cache, '{}');

      const result = await logout.execute(buildAuthDeps({ logLevel: 'error' }).auth);

      expect([result.ok, existsSync(cache)]).toEqual([true, false]);
    } finally {
      rmSync(home, { recursive: true, force: true });
    }
  });
});

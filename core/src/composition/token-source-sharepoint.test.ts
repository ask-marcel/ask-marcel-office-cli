import { describe, expect, it } from 'bun:test';
import type { AccessToken } from '../domain/access-token.ts';
import { accessTokenUnsafe } from '../domain/access-token.ts';
import { ok } from '../domain/result.ts';
import { sharePointHostUnsafe } from '../domain/sharepoint-host.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '../test-helpers/jwt.ts';
import { createProcessRunnerFake } from '../test-helpers/process-runner-fake.ts';
import { createEnvThenHelperSharePointTokenSource } from './token-source.ts';

const HOST = sharePointHostUnsafe('contoso-my.sharepoint.com');
const expiresOn = Math.floor(Date.now() / 1000) + 3600;
const tokenFrom = (from: string): AccessToken => accessTokenUnsafe(unsignedJwt({ exp: expiresOn, aud: `https://${HOST}`, from }));

describe('the SharePoint token source of a package that takes its tokens from the auth package', () => {
  it('takes the token of its variable and starts no helper, and runs the helper for the host when the variable is not set', async () => {
    const [own, minted] = [tokenFrom('env'), tokenFrom('helper')];
    const runner = createProcessRunnerFake(() => ok({ exitCode: 0, stdout: JSON.stringify({ accessToken: minted, expiresOn }) }));
    const sourceFor = (env: Readonly<Record<string, string>>): ReturnType<typeof createEnvThenHelperSharePointTokenSource> =>
      createEnvThenHelperSharePointTokenSource({ home: '/virtual/home', env, fs: createFileSystemFake(), runner, interactive: false });
    expect(await sourceFor({ ASKMARCEL_TOKEN_SHAREPOINT: own, ASKMARCEL_TOKEN_COMMAND: '/opt/token.js' }).sharePointToken(HOST)).toEqual(ok(own));
    expect(runner.calls).toEqual([]);
    expect(await sourceFor({ ASKMARCEL_TOKEN_COMMAND: '/opt/token.js' }).sharePointToken(HOST)).toEqual(ok(minted));
    expect(runner.calls.map((call) => call.args)).toEqual([['--tier', 'sharepoint', '--host', HOST]]);
  });
});

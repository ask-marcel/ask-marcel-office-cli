import { afterEach, beforeEach, describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import type { FetchMock } from '@ask-marcel/office-core/test-helpers/fetch-mock.ts';
import { installFetchMock } from '@ask-marcel/office-core/test-helpers/fetch-mock.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import type { ProcessRunnerFake } from '@ask-marcel/office-core/test-helpers/process-runner-fake.ts';
import { createProcessRunnerFake } from '@ask-marcel/office-core/test-helpers/process-runner-fake.ts';
import type { TokenSourceOptions } from '../index.ts';
import { createEnvThenHelperTokenSource, createWriteClient } from '../index.ts';
import type { WriteTokenSourceOptions } from './write-token-source.ts';

// The `interactive` option of the write library: a program says if a person is
// there. The cases give the library a virtual home and a helper that starts no
// process. The tier variable of this process holds a decoy for each case: a
// function that ignores its options signs with the decoy, and starts no helper
// of this computer.

const HELPER = '/opt/ask-marcel/auth/dist/token.js';
const VARIABLE = 'ASKMARCEL_TOKEN_BASIC';
const inAnHour = (): number => Math.floor(Date.now() / 1000) + 3600;
const graphToken = (from: string): string => unsignedJwt({ aud: 'https://graph.microsoft.com', exp: inAnHour(), from });

const answeringHelper = (token: string): ProcessRunnerFake =>
  createProcessRunnerFake(() => ok({ exitCode: 0, stdout: `${JSON.stringify({ accessToken: token, expiresOn: inAnHour() })}\n` }));

const refusingHelper = (): ProcessRunnerFake =>
  createProcessRunnerFake(() => ok({ exitCode: 1, stdout: `${JSON.stringify({ errorCode: 'not_authenticated', tier: 'basic', message: 'no token', remedy: 'run login' })}\n` }));

// What the program gives (`interactive`), with the home, the helper and the runner of the test.
const programOptions = (runner: ProcessRunnerFake, chosen: TokenSourceOptions): WriteTokenSourceOptions => ({
  ...chosen,
  env: { ASKMARCEL_TOKEN_COMMAND: HELPER },
  home: '/virtual/home',
  fs: createFileSystemFake(),
  runner,
});

const helperRuns = (runner: ProcessRunnerFake): ReadonlyArray<ReadonlyArray<unknown>> => runner.calls.map((call) => [call.options.stdin, call.options.timeoutMs]);

let saved: string | undefined;
let fetches: FetchMock | undefined;

beforeEach(() => {
  saved = process.env[VARIABLE];
  process.env[VARIABLE] = graphToken('decoy');
});

afterEach(() => {
  fetches?.restore();
  fetches = undefined;
  if (saved === undefined) delete process.env[VARIABLE];
  else process.env[VARIABLE] = saved;
});

describe('the interactive option of the write library', () => {
  it('gives the token helper no terminal and 90 seconds when the program says that no person is there', async () => {
    const token = graphToken('helper');
    const runner = answeringHelper(token);
    const source = createEnvThenHelperTokenSource(programOptions(runner, { interactive: false }));
    expect(await source.graphToken('basic')).toEqual(ok(accessTokenUnsafe(token)));
    expect(helperRuns(runner)).toEqual([['ignore', 90_000]]);
  });

  it('gives the token helper the terminal and 13 minutes when the program says that a person is there', async () => {
    const runner = answeringHelper(graphToken('helper'));
    await createEnvThenHelperTokenSource(programOptions(runner, { interactive: true })).graphToken('basic');
    expect(helperRuns(runner)).toEqual([['inherit', 780_000]]);
  });

  it('returns the error of the helper after one run with no terminal when no person is there and the session has no token', async () => {
    const runner = refusingHelper();
    const result = await createEnvThenHelperTokenSource(programOptions(runner, { interactive: false })).graphToken('basic');
    const error = result.ok ? undefined : result.error;
    expect([error?.type, error?.type === 'auth_failed' ? error.code : undefined]).toEqual(['auth_failed', 'not_authenticated']);
    expect(helperRuns(runner)).toEqual([['ignore', 90_000]]);
  });

  it('signs a Graph GET of the write client with the token of a helper that got no terminal', async () => {
    const token = graphToken('helper');
    const runner = answeringHelper(token);
    fetches = installFetchMock([{ match: () => true, respond: () => new Response(JSON.stringify({ id: 'me' }), { headers: { 'content-type': 'application/json' } }) }]);
    expect(await createWriteClient(programOptions(runner, { interactive: false })).get('/me')).toEqual(ok({ id: 'me' }));
    const headers = fetches.calls[0]?.init?.headers as Record<string, string> | undefined;
    expect([headers?.['Authorization'], ...helperRuns(runner)]).toEqual([`Bearer ${token}`, ['ignore', 90_000]]);
  });

  it('gives the helper of the write client the terminal when the program says that a person is there', async () => {
    const runner = answeringHelper(graphToken('helper'));
    fetches = installFetchMock([{ match: () => true, respond: () => new Response('{}', { headers: { 'content-type': 'application/json' } }) }]);
    await createWriteClient(programOptions(runner, { interactive: true })).get('/me');
    expect(helperRuns(runner)).toEqual([['inherit', 780_000]]);
  });
});

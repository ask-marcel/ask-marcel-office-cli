import { afterEach, describe, expect, it } from 'bun:test';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { sharePointHostUnsafe } from '@ask-marcel/office-core/domain/sharepoint-host.ts';
import type { FetchMock } from '@ask-marcel/office-core/test-helpers/fetch-mock.ts';
import { installFetchMock } from '@ask-marcel/office-core/test-helpers/fetch-mock.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { createProcessRunnerFake } from '@ask-marcel/office-core/test-helpers/process-runner-fake.ts';
import { buildDeps } from './build-deps.ts';

// The SharePoint reader of the graph that the CLI and the MCP server run on: it
// signs with ASKMARCEL_TOKEN_SHAREPOINT when it is set, else with the token
// that the helper of the auth package gives for the host.

const HOST = sharePointHostUnsafe('contoso-my.sharepoint.com');
const HELPER = '/opt/ask-marcel/dist/token.js';
const inAnHour = (): number => Math.floor(Date.now() / 1000) + 3600;
const tokenFrom = (from: string): string => unsignedJwt({ aud: `https://${HOST}`, exp: inAnHour(), from });

let fetches: FetchMock | undefined;
afterEach(() => fetches?.restore());

const sharePointAnswers = (): FetchMock => installFetchMock([{ match: () => true, respond: () => Response.json({ value: [] }) }]);

const authorizationOf = (mock: FetchMock): string | null => new Headers(mock.calls[0]?.init?.headers).get('authorization');

describe('the SharePoint token the CLI and the MCP server sign with', () => {
  it('is the one the token helper prints for the host of the request', async () => {
    fetches = sharePointAnswers();
    const token = tokenFrom('helper');
    const runner = createProcessRunnerFake(() => ok({ exitCode: 0, stdout: `${JSON.stringify({ accessToken: token, expiresOn: inAnHour() })}\n` }));
    const deps = buildDeps({ home: '/virtual/home', env: { ASKMARCEL_TOKEN_COMMAND: HELPER }, fs: createFileSystemFake(), processRunner: runner, interactive: false });
    expect(await deps.graph.getSharePoint?.(HOST, '/_api/v2.1/drives', 'json')).toEqual(ok({ value: [] }));
    expect(runner.calls.map((call) => [call.command, ...call.args, call.options.stdin])).toEqual([[HELPER, '--tier', 'sharepoint', '--host', HOST, 'ignore']]);
    expect(authorizationOf(fetches)).toBe(`Bearer ${token}`);
  });

  it('is the one in ASKMARCEL_TOKEN_SHAREPOINT when that variable is set, and the helper does not run', async () => {
    fetches = sharePointAnswers();
    const token = tokenFrom('variable');
    const runner = createProcessRunnerFake(() => ok({ exitCode: 2, stdout: '' }));
    const env = { ASKMARCEL_TOKEN_COMMAND: HELPER, ASKMARCEL_TOKEN_SHAREPOINT: token };
    const deps = buildDeps({ home: '/virtual/home', env, fs: createFileSystemFake(), processRunner: runner, interactive: false });
    expect(await deps.graph.getSharePoint?.(HOST, '/_api/v2.1/drives', 'json')).toEqual(ok({ value: [] }));
    expect(runner.calls).toEqual([]);
    expect(authorizationOf(fetches)).toBe(`Bearer ${token}`);
  });
});

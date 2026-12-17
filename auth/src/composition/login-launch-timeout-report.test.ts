import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { AuthLadder } from '../infra/auth.ts';
import { fakeAuthManager } from '../test-helpers/auth-manager-fake.ts';
import { buildAuthCli } from './auth-program.ts';
import { buildAuthMcpServer } from './auth-server.ts';

// A run from cron reads the error code and not the message: a browser that did
// not start is not a cancelled sign-in, and the next run can succeed.

const slowBrowser = (): AuthLadder =>
  fakeAuthManager({ getAccessToken: async () => ({ ok: false, error: { type: 'auth_failed', message: 'The browser started too slowly.', code: 'browser_launch_timeout' } }) });

const loginOnCli = async (auth: AuthLadder): Promise<string> => {
  const original = process.stdout.write.bind(process.stdout);
  let out = '';
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    out += typeof chunk === 'string' ? chunk : new TextDecoder().decode(chunk);
    return true;
  };
  try {
    await buildAuthCli({ auth, logger: createLoggerFake(), fs: createFileSystemFake() }).parseAsync(['node', 'ask-marcel-office-auth', '--output', 'json', 'login']);
  } finally {
    process.stdout.write = original;
  }
  return out;
};

describe('a login whose browser did not start', () => {
  it('gives the error code browser_launch_timeout on the CLI', async () => {
    const answer: unknown = JSON.parse(await loginOnCli(slowBrowser()));
    expect(answer).toMatchObject({ ok: false, error: 'The browser started too slowly.', errorCode: 'browser_launch_timeout' });
  });

  // The text envelope of a tool has no line for the error code.
  it('gives its own message, and not a cancelled sign-in, on the MCP server', async () => {
    const [clientSide, serverSide] = InMemoryTransport.createLinkedPair();
    const client = new Client({ name: 'test', version: '0.0.0' });
    await Promise.all([buildAuthMcpServer({ auth: slowBrowser(), version: '0.0.0' }).connect(serverSide), client.connect(clientSide)]);
    const result = await client.callTool({ name: 'login', arguments: {} });
    expect(result.isError).toBe(true);
    expect(JSON.stringify(result.content)).toContain('The browser started too slowly.');
    expect(JSON.stringify(result.content)).not.toContain('cancelled');
  });
});

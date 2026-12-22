import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createLoggerFake } from '@ask-marcel/office-core/test-helpers/logger-fake.ts';
import type { AuthLadder } from '../infra/auth.ts';
import { fakeAuthManager } from '../test-helpers/auth-manager-fake.ts';
import type { AuthError } from '../use-cases/ports/auth-session.ts';
import { buildAuthCli } from './auth-program.ts';
import { buildAuthMcpServer } from './auth-server.ts';

// `login --keep-alive` on the CLI and `keepAlive: true` on the MCP `login` tool
// run the same check. The code of a failure tells a job if a person is needed.

const NEEDS_PERSON: AuthError = { type: 'auth_failed', message: 'Microsoft asks. Run `{auth-bin} login`.', code: 'sign_in_needs_person' };

type Recorded = AuthLadder & { readonly calls: string[] };
const sessionThat = (failure?: AuthError): Recorded => {
  const calls: string[] = [];
  const auth = fakeAuthManager({
    getAccessToken: async () => {
      calls.push('login');
      return ok(accessTokenUnsafe('tok'));
    },
    keepAlive: {
      refreshBasic: async () => ok(accessTokenUnsafe('tok')),
      lastFailedTry: async () => undefined,
      canReachMicrosoft: async () => true,
      signInSilently: async () => {
        calls.push('silent sign-in');
        return failure === undefined ? ok(undefined) : err(failure);
      },
    },
  });
  return Object.assign(auth, { calls });
};

const onCli = async (
  auth: AuthLadder,
  argv: ReadonlyArray<string>
): Promise<{ readonly ok: boolean; readonly data?: unknown; readonly errorCode?: string; readonly error?: string; readonly failures: number }> => {
  const original = process.stdout.write.bind(process.stdout);
  let out = '';
  let failures = 0;
  process.stdout.write = (chunk: string | Uint8Array): boolean => {
    out += typeof chunk === 'string' ? chunk : new TextDecoder().decode(chunk);
    return true;
  };
  try {
    const cli = buildAuthCli({ auth: fakeAuthManager(), makeLoginAuth: () => auth, logger: createLoggerFake(), fs: createFileSystemFake(), onCommandError: () => (failures += 1) });
    await cli.parseAsync(['node', 'ask-marcel-office', '--output', 'json', 'login', ...argv]);
  } finally {
    process.stdout.write = original;
  }
  return { ...(JSON.parse(out) as { ok: boolean }), failures };
};

const onMcp = async (auth: AuthLadder, args: Record<string, unknown>): Promise<string> => {
  const server = buildAuthMcpServer({ auth: fakeAuthManager(), makeLoginAuth: () => auth, version: '9.9.9' });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const result = await client.callTool({ name: 'login', arguments: args });
  return (result as { content: ReadonlyArray<{ text?: string }> }).content.map((c) => c.text ?? '').join('');
};

describe('login --keep-alive on the CLI', () => {
  it('renews the session silently, starts no normal sign-in, and answers with the session', async () => {
    const auth = sessionThat();
    expect(await onCli(auth, ['--keep-alive'])).toMatchObject({ ok: true, data: { status: 'authenticated', renewed: true, session: { reason: expect.any(String) } } });
    expect(auth.calls).toEqual(['silent sign-in']);
  });

  it('ends as a failed command, with the code that asks for a person, and names the command to run', async () => {
    const answer = await onCli(sessionThat(NEEDS_PERSON), ['--keep-alive']);
    expect(answer).toMatchObject({ ok: false, errorCode: 'sign_in_needs_person', error: 'Microsoft asks. Run `ask-marcel-office-auth login`.', failures: 1 });
  });

  it.each(['--renew', '--force'])('gives way to %s, which a person asks for', async (flag) => {
    const auth = sessionThat();
    await onCli(auth, ['--keep-alive', flag]);
    expect(auth.calls).toEqual(['login']);
  });
});

describe('keepAlive on the login tool of the MCP server', () => {
  it('runs the same check as the CLI', async () => {
    const auth = sessionThat();
    expect(await onMcp(auth, { keepAlive: true })).toContain('renewed: true');
    expect(auth.calls).toEqual(['silent sign-in']);
  });

  it('gives the code that asks for a person', async () => {
    expect(await onMcp(sessionThat(NEEDS_PERSON), { keepAlive: true })).toContain('sign_in_needs_person');
  });

  it.each(['renew', 'force'])('gives way to %s', async (name) => {
    const auth = sessionThat();
    await onMcp(auth, { keepAlive: true, [name]: true });
    expect(auth.calls).toEqual(['login']);
  });
});

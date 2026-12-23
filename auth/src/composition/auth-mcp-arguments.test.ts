import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { accessTokenUnsafe } from '@ask-marcel/office-core/domain/access-token.ts';
import { ok } from '@ask-marcel/office-core/domain/result.ts';
import { unsignedJwt } from '@ask-marcel/office-core/test-helpers/jwt.ts';
import { fakeAuthManager } from '../test-helpers/auth-manager-fake.ts';
import { buildAuthMcpServer } from './auth-server.ts';

// A wrong argument starts no sign-in: `login` opens a browser, and `force`
// deletes the "Stay signed in" cookie (MCP audit 2026-12-23, G1).

type Answer = { readonly failed: boolean; readonly text: string; readonly signIns: number };

const connect = async (onSignIn: () => void = () => undefined): Promise<Client> => {
  const auth = fakeAuthManager({
    getAccessToken: async () => {
      onSignIn();
      return ok(accessTokenUnsafe(unsignedJwt({ aud: 'https://graph.microsoft.com' })));
    },
  });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), buildAuthMcpServer({ auth, version: '1.0.0' }).server.connect(serverTransport)]);
  return client;
};

const answerOf = async (name: string, args?: Record<string, unknown>): Promise<Answer> => {
  let signIns = 0;
  const client = await connect(() => {
    signIns += 1;
  });
  const result = (await client.callTool({ name, ...(args === undefined ? {} : { arguments: args }) })) as { isError?: boolean; content: ReadonlyArray<{ text?: string }> };
  return { failed: result.isError === true, text: result.content.map((part) => part.text ?? '').join(''), signIns };
};

describe('an argument that a tool of the auth server does not have', () => {
  it.each([
    ['forced', 'force'],
    ['keep-alive', 'keepAlive'],
  ])('stops login before the sign-in when the caller wrote %s, and names %s', async (wrong, right) => {
    const { failed, text, signIns } = await answerOf('login', { [wrong]: true });
    expect({ failed, signIns }).toEqual({ failed: true, signIns: 0 });
    expect(text).toContain(`\`${wrong}\` is not an argument of this tool, so nothing ran. Did you mean \`${right}\`? The arguments are \`force\`, \`renew\`, \`keepAlive\`.`);
  });

  it('is refused by status, which takes none', async () => {
    const { failed, text } = await answerOf('status', { tier: 'basic' });
    expect(failed).toBe(true);
    expect(text).toContain('`tier` is not an argument of this tool, so nothing ran. This tool takes no arguments.');
  });
});

describe('the tools of the auth server', () => {
  it('starts a sign-in on login with a right argument', async () => {
    expect((await answerOf('login', { force: false })).signIns).toBeGreaterThan(0);
  });

  it('answers status with no arguments field at all', async () => {
    expect(await answerOf('status')).toMatchObject({ failed: false, text: expect.stringContaining('basic') });
  });

  it('show a client that no other argument is possible', async () => {
    const { tools } = await (await connect()).listTools();
    expect(tools.map((tool) => [tool.name, tool.inputSchema['additionalProperties']])).toEqual([
      ['login', false],
      ['status', false],
    ]);
  });
});

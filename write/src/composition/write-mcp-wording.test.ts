import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import { switchesAllOn } from '../test-helpers/switch-store-fake.ts';
import { commands } from '../use-cases/commands/write-commands.ts';
import { buildWriteMcpServer } from './write-server.ts';

// No page of a write teaches an agent a flag that is an argument over MCP.

const FLAGS = /--(?:dry-run|output-path|output-dir|apply)\b/;

const connect = async (): Promise<Client> => {
  const server = buildWriteMcpServer({ graph: createMailboxFake().graph, fs: createFileSystemFake(), switches: switchesAllOn(), version: '1.0.0' });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  return client;
};

const textOf = async (client: Client, name: string, args: Record<string, unknown>): Promise<string> =>
  ((await client.callTool({ name, arguments: args })) as { content: ReadonlyArray<{ text?: string }> }).content.map((part) => part.text ?? '').join('');

describe('the write server over MCP', () => {
  it('names no such flag on the page of any command, nor in the list', async () => {
    const client = await connect();
    const names = [...Object.keys(commands), 'undo'];
    const pages = await Promise.all(names.map(async (command) => [command, await textOf(client, 'get-command-docs', { command })] as const));
    expect(pages.filter(([, page]) => FLAGS.test(page)).map(([name]) => name)).toEqual([]);
    expect(await textOf(client, 'list-commands', {})).not.toMatch(FLAGS);
  });

  it('gives an example that the server takes, for each write with a dry-run', async () => {
    const client = await connect();
    const planned = Object.entries(commands).filter(([, command]) => command.meta.undo !== undefined);
    expect(planned.length).toBeGreaterThan(30);
    const refused = await Promise.all(
      planned.map(async ([command]) => {
        const page = await textOf(client, 'get-command-docs', { command });
        const [, tool = '', json = '{}'] = /Call the tool `([a-z-]+)` with:\n\n```json\n(.*)\n```/.exec(page) ?? [];
        if (!page.includes('Call the tool')) return [];
        const answer = await textOf(client, tool, JSON.parse(json) as Record<string, unknown>);
        return /unknown_parameter|not an argument|cli_unknown_command|Invalid arguments|run-(?:write|destructive)-command instead/.test(answer)
          ? [`${command}: ${answer.slice(0, 200)}`]
          : [];
      })
    );
    expect(refused.flat()).toEqual([]);
  });

  it('shows the undo as two tools', async () => {
    const page = await textOf(await connect(), 'get-command-docs', { command: 'undo' });
    expect(page).toContain('Show the undo of a write run, or do it with the tool `undo-apply`.');
    expect(page).toContain('Call the tool `undo` with this, then the tool `undo-apply` with the same:\n\n```json\n{"runId":"20261118T090507Z-0a1b2c3d"}\n```');
  });
});

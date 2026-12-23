import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { createMailboxFake } from '../test-helpers/mailbox-fake.ts';
import { switchesAllOn } from '../test-helpers/switch-store-fake.ts';
import { buildWriteMcpServer } from './write-server.ts';

// The help of the tool `config` had no `drive`, so an agent could not know that
// this group exists (MCP audit 2026-12-23, G4).

describe('the help of the MCP tool config', () => {
  it('names each group of switches, `drive` too', async () => {
    const server = buildWriteMcpServer({ graph: createMailboxFake().graph, fs: createFileSystemFake(), switches: switchesAllOn(), version: '1.0.0' });
    const client = new Client({ name: 'test client', version: '1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
    const config = (await client.listTools()).tools.find((tool) => tool.name === 'config');
    expect(JSON.stringify(config?.inputSchema)).toContain('group names (mail-drafts, mail-state, todo, planner, calendar, drive) or `all`');
  });
});

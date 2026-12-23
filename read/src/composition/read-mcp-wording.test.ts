import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { expect, it } from 'bun:test';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { buildMcpServer } from './mcp.ts';
import { commands } from './read-commands.ts';

// Over MCP, `--output-path` and `--output-dir` are the arguments `outputPath`
// and `outputDir`: no page of a read command teaches the flags.
it('no docs page of a read command over MCP names a flag that is an argument there', async () => {
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  const server = buildMcpServer({ graph: fakeGraphClient(), fs: createFileSystemFake() });
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const pages = await Promise.all(
    Object.keys(commands).map(async (command) => {
      const answer = (await client.callTool({ name: 'get-command-docs', arguments: { command } })) as { content: ReadonlyArray<{ text?: string }> };
      return [command, answer.content.map((part) => part.text ?? '').join('')] as const;
    })
  );
  expect(pages.length).toBeGreaterThan(200);
  expect(pages.filter(([, page]) => /--(?:dry-run|output-path|output-dir)\b/.test(page)).map(([name]) => name)).toEqual([]);
});

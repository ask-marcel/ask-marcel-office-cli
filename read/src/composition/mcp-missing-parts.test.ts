import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import { createFileSystemFake } from '@ask-marcel/office-core/test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '@ask-marcel/office-core/test-helpers/graph-client-fake.ts';
import { buildMcpServer } from './mcp.ts';

describe('an answer over MCP that does not hold everything', () => {
  it('names a refused picture of a mail with its error, as the command line does', async () => {
    const picture = { id: 'a1', name: 'chart.png', contentType: 'image/png', size: 9, isInline: true, contentId: 'chart@mail' };
    const graph = fakeGraphClient({
      get: async (path) => {
        if (path.includes('/attachments?')) return ok({ value: [picture] });
        if (path.includes('/attachments/')) return err({ type: 'api_error', status: 429, message: 'TooManyRequests' });
        return ok({ subject: 'Budget', body: { contentType: 'html', content: '<p>Hello <img src="cid:chart@mail"></p>' } });
      },
    });
    const server = buildMcpServer({ graph, fs: createFileSystemFake(), version: '9.9.9' });
    const client = new Client({ name: 'test client', version: '1.0' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);

    const params = { 'message-id': 'm1', 'inline-images': 'true' };
    const result = await client.callTool({ name: 'run-command', arguments: { command: 'convert-mail-to-markdown', params } });
    const answer = JSON.stringify(result);

    expect((result as { isError?: boolean }).isError).not.toBe(true);
    expect(answer).toContain('chart.png');
    expect(answer).toContain('TooManyRequests');
  });
});

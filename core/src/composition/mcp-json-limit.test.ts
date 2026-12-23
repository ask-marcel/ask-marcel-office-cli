import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'bun:test';
import { ok } from '../domain/result.ts';
import { fakeCommand, fakeCommandPackage } from '../test-helpers/command-package-fake.ts';
import { createFileSystemFake } from '../test-helpers/filesystem-fake.ts';
import { fakeGraphClient } from '../test-helpers/graph-client-fake.ts';
import { buildMcpShell } from './mcp-shell.ts';

// A client closes the connection on a message above its own limit (10 MB), and
// a JSON answer had none: 12 MB went out in one message (review, 2026-12-23).

const option = (name: string): { name: string; key: string; required: boolean; description: string } => ({ name, key: name, required: false, description: name });

const run = async (tool: string, command: string, body: string): Promise<{ readonly failed: boolean; readonly text: string }> => {
  const execute = async (): Promise<ReturnType<typeof ok>> => ok({ value: [{ id: '1', body }] });
  const registry = {
    'list-widgets': { ...fakeCommand({ options: [option('select'), option('top')] }), execute },
    'get-widget': { ...fakeCommand({ options: [option('select')] }), execute },
    'next-widgets': { ...fakeCommand({ options: [] }), execute },
    'save-widget-draft': { ...fakeCommand({ graphMethod: 'POST', effect: 'draft', options: [] }), execute },
  };
  const server = buildMcpShell({ commandPackage: fakeCommandPackage({ registry }), graph: fakeGraphClient(), fs: createFileSystemFake() });
  const client = new Client({ name: 'test client', version: '1.0' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  await Promise.all([client.connect(clientTransport), server.server.connect(serverTransport)]);
  const result = (await client.callTool({ name: tool, arguments: { command } })) as { isError?: boolean; content: ReadonlyArray<{ text?: string }> };
  return { failed: result.isError === true, text: result.content.map((part) => part.text ?? '').join('') };
};

describe('a JSON answer above 8 MB over MCP', () => {
  it.each([
    ['list-widgets', 'Ask for less: give `select` in `params` (fewer fields), or `top` (fewer items).'],
    ['get-widget', 'Ask for less: give `select` in `params` (fewer fields).'],
    ['next-widgets', 'Ask for less: a smaller range, or fewer items for each page.'],
  ])('is refused for %s, and the error says how to get less', async (command, remedy) => {
    const { failed, text } = await run('run-command', command, 'a'.repeat(9_000_000));
    expect(failed).toBe(true);
    expect(text).toContain(`${command} returned 9.0 MB, more than the limit of 8 MB for one answer. ${remedy}`);
    expect(text).toContain('code: answer_too_large');
    expect(text.length).toBeLessThan(2_000);
  });

  it('counts the bytes of the message, where a quote has two and an accent has two', async () => {
    expect((await run('run-command', 'list-widgets', '"'.repeat(4_100_000))).failed).toBe(true);
    expect((await run('run-command', 'list-widgets', 'é'.repeat(4_100_000))).failed).toBe(true);
    expect((await run('run-command', 'list-widgets', 'a'.repeat(7_900_000))).failed).toBe(false);
  });

  it('is given whole for a write, because the change is done and its run id is in the answer', async () => {
    expect((await run('run-write-command', 'save-widget-draft', 'a'.repeat(9_000_000))).failed).toBe(false);
  });
});
